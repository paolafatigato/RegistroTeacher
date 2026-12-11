// =====================================================================
//  FIREBASE CONFIGURATION
//  Legge le classi dal progetto classroomanager (Realtime Database)
// =====================================================================
const FIREBASE_CONFIG = {
  apiKey: "AIzaSyA6O12KFRkZ4gGBi2LEGKZni33c3a2NBcU",
  authDomain: "classroomanager.firebaseapp.com",
  databaseURL: "https://classroomanager-default-rtdb.europe-west1.firebasedatabase.app",
  projectId: "classroomanager",
  storageBucket: "classroomanager.firebasestorage.app",
  messagingSenderId: "995055049853",
  appId: "1:995055049853:web:5b3674ae12f7c0b504e514"
};

// =====================================================================
//  STRUTTURA DEL DATABASE classroomanager:
//  /users/{uid}/classes/[array]
//    - id: "1769021271490"         ← ID della classe
//    - name: "1A"                  ← nome della classe
//    - students: [                 ← array di studenti (NO campo id!)
//        { fullName: "Rossi Mario", displayName: "Mario R." },
//        ...
//      ]
//    - seatingByClassroom: { ... }
//
//  IMPORTANTE: gli studenti non hanno un campo "id" proprio.
//  Usiamo "fullName" (es. "Rossi Mario") come identificatore stabile.
// =====================================================================
// Non modificare questo campo — è quello usato da classroomanager
const FB_STUDENT_FULLNAME_FIELD = "fullName";    // identificatore stabile
const FB_STUDENT_DISPLAY_FIELD  = "displayName"; // nome visualizzato (es. "Mario R.")

// =====================================================================
//  VISTA GENITORI — costanti
//  IMPORTANTE: queste "const" devono stare in cima al file (non vicino al
//  resto del codice della vista Genitori più sotto) perché il primissimo
//  render() dell'app viene chiamato in modo sincrono da init(), molto
//  presto nello script: se queste costanti fossero dichiarate più in
//  basso nel file, verrebbero referenziate PRIMA di essere inizializzate
//  ("temporal dead zone") e l'intero script si bloccherebbe con un errore,
//  interrompendo silenziosamente anche funzionalità non correlate (es. il
//  copia/incolla multi-cella di Valutazione).
// =====================================================================

// Le 3 scelte del docente per COME mostrare le sezioni ai genitori
// (si applicano a tutte le sezioni della verifica, non sezione per sezione)
const PARENT_SECTIONS_MODES = {
  grade:     { label: "🔢 Voti delle sezioni" },
  indicator: { label: "🟢🟡🔴 Indicatore" },
  hidden:    { label: "— Niente" },
};
const PARENT_SECTIONS_MODE_ORDER = ["grade", "indicator", "hidden"];

// I 3 livelli dell'indicatore, calcolati automaticamente dalla sufficienza
// (non sono scelti dal docente: si autogenerano dal rapporto voto/max)
const PARENT_INDICATOR_LEVELS = {
  good: { label: "🟢 Ottimo" },
  mid:  { label: "🟡 OK" },
  bad:  { label: "🔴 Da migliorare" },
};
const PARENT_INDICATOR_GOOD_RATIO = 0.8; // ≥ 80% → 🟢 Ottimo
const PARENT_INDICATOR_MID_RATIO = 0.6;  // ≥ 60% (sufficienza) → 🟡 OK, sotto → 🔴

// URL pubblico della pagina genitori: usato per pre-compilare le email che
// comunicano le credenziali di accesso. Se cambia il percorso su GitHub
// Pages, aggiornare solo qui.
const PARENT_PORTAL_URL = "https://paolafatigato.github.io/RegistroTeacher/genitori.html";

// =====================================================================
//  Firebase globals
// =====================================================================
let fbApp = null;
let fbDb = null;
let fbAuth = null;
let fbUser = null;
let fbClassesUnsubscribe = null;  // listener classi (read-only da classroomanager)
let fbGradingUnsubscribe = null;  // listener voti/test (read-write, nostro)
let fbSaveTimer = null;           // debounce per non scrivere su Firebase a ogni tasto
let fbGradingLoaded = false;      // true dopo il primo snapshot dei voti: prima di allora NON si scrive (si sovrascriverebbe il cloud con la cache locale)
let fbBaseline = null;            // ultimo stato dei voti che sappiamo essere sul cloud: le scritture inviano SOLO ciò che è cambiato rispetto a questo
let fbPendingWrites = 0;          // scritture inviate e non ancora confermate dal server
let fbDeferredSnapshot = null;    // aggiornamento remoto rimandato perché si sta scrivendo in un campo di testo
let tableRenderTimer = null;      // debounce per non ricaricare la tabella durante navigazione frecce
let commentModalContext = null;   // contesto cella aperta nel dialog commento
let isNavigatingWithArrows = false; // flag per evitare renderTestTable durante navigazione frecce

// =====================================================================
//  STORAGE KEY (invariato)
// =====================================================================
const STORAGE_KEY = "teacher-grading-data-v1";

// Nota: le classi NON sono in defaultData perché arrivano da Firebase.
// Se Firebase non è connesso o l'utente non è autenticato,
// lo stato partirà con classes = [].
const DEFAULT_SUBSECTION_CATEGORIES = ["Grammatica", "Lessico", "Performance", "Creatività", "Memoria", "Altro"];

const defaultData = {
  classes: [],
  settings: {
    subjects: [],    // array di stringhe – materie salvate
    categories: [],  // array di stringhe – categorie salvate
    subsectionCategories: [...DEFAULT_SUBSECTION_CATEGORIES], // competenze per le subsection (menu a tendina)
    classColors: {}, // { classId: "#hexcolor" }
  },
  tests: [
    {
      id: "test-1",
      title: "English Midterm Exam",
      sections: [
        {
          id: "sec-grammar",
          name: "Grammar",
          weight: 2,
          max: 10,
          subsections: [
            { id: "sub-g1", name: "Exercise 1", weight: 1, max: 3 },
            { id: "sub-g2", name: "Exercise 2", weight: 1, max: 3 },
            { id: "sub-g3", name: "Exercise 3", weight: 1, max: 4 },
          ],
        },
        {
          id: "sec-vocab",
          name: "Vocabulary",
          weight: 1,
          max: 8,
          subsections: [{ id: "sub-v1", name: "Exercise 4", weight: 1, max: 8 }],
        },
        {
          id: "sec-read",
          name: "Reading",
          weight: 3,
          max: 15,
          subsections: [],
        },
        {
          id: "sec-write",
          name: "Writing",
          weight: 2,
          max: 12,
          subsections: [],
        },
      ],
    },
  ],
  selectedClassId: "class-1",
  selectedTestId: "test-1",
  selectedTestVersionId: null,
  selectedConfigVersionId: null,
  view: "home",
  archivedTests: [], // verifiche archiviate a inizio anno, riusabili come modello
};

const state = loadState();

const navHomeBtn = document.getElementById("navHomeBtn");
const navTestsBtn = document.getElementById("navTestsBtn");
const navEvaluationBtn = document.getElementById("navEvaluationBtn");
const navParentsBtn = document.getElementById("navParentsBtn");
const navConfigBtn = document.getElementById("navConfigBtn");

const homeView = document.getElementById("homeView");
const classView = document.getElementById("classView");
const testsView = document.getElementById("testsView");
const testView = document.getElementById("testView");
const configView = document.getElementById("configView");
const parentsView = document.getElementById("parentsView");

const classList = document.getElementById("classList");
const newClassNameInput = document.getElementById("newClassNameInput");
const addClassBtn = document.getElementById("addClassBtn");

const backToHomeBtn = document.getElementById("backToHomeBtn");
const classSelect = document.getElementById("classSelect");
const editClassInManagerBtn = document.getElementById("editClassInManagerBtn");
const deleteClassBtn = document.getElementById("deleteClassBtn");
const classStudentsTable = document.getElementById("classStudentsTable");

const testsList = document.getElementById("testsList");
const addTestBtn = document.getElementById("addTestBtn");

const testClassSelect = document.getElementById("testClassSelect");
const testSelect = document.getElementById("testSelect");
const testVersionSelect = document.getElementById("testVersionSelect");
const exportBtn = document.getElementById("exportBtn");
const testToRubricBtn = document.getElementById("testToRubricBtn");
const gradeTable = document.getElementById("gradeTable");

const parentsClassSelect = document.getElementById("parentsClassSelect");
const parentsTestSelect = document.getElementById("parentsTestSelect");
const parentsVersionSelect = document.getElementById("parentsVersionSelect");
const parentsList = document.getElementById("parentsList");
const parentsClassDefaultSelect = document.getElementById("parentsClassDefaultSelect");
const parentsClassDefaultStatus = document.getElementById("parentsClassDefaultStatus");
const parentsRubricToggleBtn = document.getElementById("parentsRubricToggleBtn");
const publishParentsBtn = document.getElementById("publishParentsBtn");
const parentsPublishStatus = document.getElementById("parentsPublishStatus");
const parentsAccountsList = document.getElementById("parentsAccountsList");
const warningArea = document.getElementById("warningArea");
const facilitatedActionArea = document.getElementById("facilitatedActionArea");

const rubricView = document.getElementById("rubricView");
const rubricTestSelect = document.getElementById("rubricTestSelect");
const rubricVersionSelect = document.getElementById("rubricVersionSelect");
const rubricTable = document.getElementById("rubricTable");
const rubricPrintBtn = document.getElementById("rubricPrintBtn");
const rubricEmptyState = document.getElementById("rubricEmptyState");
const rubricPrintTitle = document.getElementById("rubricPrintTitle");

const configTestSelect = document.getElementById("configTestSelect");
const testTitleInput = document.getElementById("testTitle");
const configVersionSelect = document.getElementById("configVersionSelect");
const versionNameInput = document.getElementById("versionNameInput");
const facilitatedVersionSelect = document.getElementById(
  "facilitatedVersionSelect"
);
const addVersionBtn = document.getElementById("addVersionBtn");
const addSectionBtn = document.getElementById("addSectionBtn");
const sectionsContainer = document.getElementById("sectionsContainer");

const sectionTemplate = document.getElementById("sectionTemplate");
const subsectionTemplate = document.getElementById("subsectionTemplate");

// ── Variabili di stato dichiarate qui, PRIMA di init() ──────────────────
// In origine erano dichiarate molto più in basso nel file (con `let`, a
// centinaia di righe di distanza). init() può però raggiungerle prima
// (tramite il caricamento dati di Firebase, che chiama render() in modo
// asincrono): se questo succede prima che l'interprete arrivi a quelle
// righe, la variabile resta bloccata per sempre in "temporal dead zone" e
// ogni lettura successiva lancia "Cannot access ... before initialization",
// mandando in crash il pannello Verifiche e il pulsante "Nuova verifica".
// Dichiararle qui in cima le rende sempre disponibili fin dal primo istante.
let _archivedTestsPanelOpen = false;
let _selectedArchivedTestTemplate = null;
let _archivedTestPickerBuilt = false;
let _newTestClassesFieldBuilt = false;
let parentAccountDialogContext = null;
let parentsAccessManagerDialog = null; // riferimento alla modale "Gestisci accessi genitori"
let parentPreviewDialog = null; // riferimento alla modale "Anteprima genitore"
let parentsAccessToastTimer = null; // timer del piccolo avviso nella modale accessi genitori
const PARENT_PREVIEW_DISPLAY_MODES = {
  grade:  { label: "Voto" },
  good:   { label: "🟢 Ottimo" },
  mid:    { label: "🟡 OK" },
  bad:    { label: "🔴 Da migliorare" },
  hidden: { label: null },
}; // usata dall'anteprima genitore (stessa logica di genitori.js)
let parentsAccessCurrentAccounts = []; // { email, password, studentName } della classe aperta nella modale, per il tasto "Invia a tutti"
// Stato di selezione multipla nella tabella voti (copia/incolla stile Excel)
let selectionState = {
  selectedInputs: new Set(),
  clipboard: null,
  clipboardLayout: null, // { rows, cols } per paste smarter
  isSelecting: false,
  startInput: null,
};
// Stato di selezione multipla nella Griglia di valutazione. Le celle si
// identificano per coordinate (riga = voto, colonna = indice sottosezione),
// così la selezione sopravvive ai re-render. Il clipboard NON si azzera
// cambiando verifica: si può copiare da una griglia e incollare in un'altra.
let rubricSelection = {
  cells: new Set(), // "riga:colonna"
  anchor: null,     // { row, col } da cui parte Shift+Click / trascinamento
  isSelecting: false,
  isRowSelecting: false, // trascinamento sui numeri dei voti (righe intere)
  clipboard: null,  // { text, grid: string[][] }
};

// Annulla/Ripristina (Ctrl+Z / Ctrl+Y) per QUALSIASI modifica ai voti —
// verifiche, sezioni/subsection, pesi, punteggi massimi, commenti,
// competenze, incolla. Vedi saveState() per come si riempie lo stack:
// ogni chiamata registra lo stato COM'ERA prima di quella modifica.
let undoStack = [];
let redoStack = [];
let lastCommittedSnapshot = null; // stato (serializzato) dopo l'ultimo saveState()
let isRestoringUndoSnapshot = false; // evita che l'undo/redo si registri da solo
const UNDO_STACK_LIMIT = 50;

init();

function init() {
  // Avvia Firebase (auth + listener classi)
  initFirebase();

  ensureClassState();
  ensureTestState();

  // Auth UI
  const loginBtn = document.getElementById("loginBtn");
  const logoutBtn = document.getElementById("logoutBtn");
  if (loginBtn) {
    loginBtn.addEventListener("click", () => {
      const provider = new firebase.auth.GoogleAuthProvider();
      fbAuth.signInWithPopup(provider).catch((err) => {
        setFirebaseStatus("❌ Login fallito: " + err.message, "error");
      });
    });
  }
  if (logoutBtn) {
    logoutBtn.addEventListener("click", () => {
      fbAuth.signOut();
    });
  }

  navHomeBtn.addEventListener("click", () => setView("home"));
  navTestsBtn.addEventListener("click", () => setView("tests"));
  navEvaluationBtn.addEventListener("click", () => setView("test"));
  if (navParentsBtn) {
    navParentsBtn.addEventListener("click", () => setView("parents"));
  }
  if (navConfigBtn) {
    navConfigBtn.addEventListener("click", () => setView("config"));
  }

  backToHomeBtn.addEventListener("click", () => setView("home"));

  addClassBtn.addEventListener("click", () => {
    alert("Le classi si creano in Classroom Manager: si apre in una nuova scheda.");
    goToClassroomManager(null, "newclass");
  });

  editClassInManagerBtn.addEventListener("click", () => {
    const selectedClass = getSelectedClass();
    if (!selectedClass) {
      return;
    }
    alert("Per rinominare la classe, aggiungere o togliere studenti usa Classroom Manager: si apre in una nuova scheda, già sulla classe giusta.");
    goToClassroomManager(selectedClass.id, null);
  });

  deleteClassBtn.addEventListener("click", () => {
    const selectedClass = getSelectedClass();
    if (!selectedClass) {
      return;
    }
    // Le classi arrivano da Classroom Manager (che gestisce anche i banchi/l'aula):
    // eliminarle da qui non le cancellerebbe davvero, tornerebbero al prossimo
    // aggiornamento da Firebase. La gestione classi resta in Classroom Manager.
    alert("Per eliminare una classe usa Classroom Manager: si apre in una nuova scheda, già sulla classe giusta.");
    goToClassroomManager(selectedClass.id, null);
  });

  classSelect.addEventListener("change", (event) => {
    state.selectedClassId = event.target.value;
    saveState();
    render();
  });

  testClassSelect.addEventListener("change", (event) => {
    state.selectedClassId = event.target.value;
    saveState();
    renderTestTable();
  });

  testSelect.addEventListener("change", (event) => {
    state.selectedTestId = event.target.value;
    alignSelectedClassToTest(state.selectedTestId);
    ensureVersionSelections();
    saveState();
    renderTestTable();
  });

  testVersionSelect.addEventListener("change", (event) => {
    state.selectedTestVersionId = event.target.value;
    saveState();
    renderTestTable();
  });

  if (rubricTestSelect) {
    rubricTestSelect.addEventListener("change", (event) => {
      state.selectedTestId = event.target.value;
      // Nuova verifica selezionata: la versione precedente potrebbe non
      // esistere più, quindi resettiamo prima di far ripartire ensureVersionSelections().
      state.selectedTestVersionId = null;
      ensureVersionSelections();
      saveState();
      renderRubricGrid();
    });
  }
  if (rubricVersionSelect) {
    rubricVersionSelect.addEventListener("change", (event) => {
      state.selectedTestVersionId = event.target.value;
      saveState();
      renderRubricGrid();
    });
  }
  if (rubricPrintBtn) {
    rubricPrintBtn.addEventListener("click", printRubricSheet);
    window.addEventListener("afterprint", removeRubricSheet);
  }
  if (rubricView) {
    initRubricClipboard();
  }

  if (parentsClassSelect) {
    parentsClassSelect.addEventListener("change", (event) => {
      state.selectedClassId = event.target.value;
      saveState();
      renderParentsView();
    });
  }
  if (parentsTestSelect) {
    parentsTestSelect.addEventListener("change", (event) => {
      state.selectedTestId = event.target.value;
      ensureVersionSelections();
      saveState();
      renderParentsView();
    });
  }
  if (parentsVersionSelect) {
    parentsVersionSelect.addEventListener("change", (event) => {
      state.selectedTestVersionId = event.target.value;
      saveState();
      renderParentsView();
    });
  }
  if (publishParentsBtn) {
    publishParentsBtn.addEventListener("click", () => publishParentsForCurrentTest());
  }
  if (parentsClassDefaultSelect) {
    parentsClassDefaultSelect.addEventListener("change", (event) => {
      const selectedClass = getSelectedClass();
      const selectedTest = getSelectedTest();
      applyClassWideSectionsMode(selectedClass, selectedTest, event.target.value);
    });
  }
  if (parentsRubricToggleBtn) {
    parentsRubricToggleBtn.addEventListener("click", () => {
      const selectedTest = getSelectedTest();
      if (!selectedTest) return;
      setTestParentsShowRubric(selectedTest, !getTestParentsShowRubric(selectedTest));
      renderParentsView();
    });
  }
  initParentAccountDialog();
  // initParentsAccessManager(); // pubblicazione disattivata per ora
  initParentPreviewDialog();

  if (configTestSelect) {
    configTestSelect.addEventListener("change", (event) => {
      state.selectedTestId = event.target.value;
      ensureVersionSelections();
      saveState();
      renderConfig();
    });
  }

  if (configVersionSelect) {
    configVersionSelect.addEventListener("change", (event) => {
      state.selectedConfigVersionId = event.target.value;
      saveState();
      renderConfig();
    });
  }

  if (versionNameInput) {
    versionNameInput.addEventListener("change", (event) => {
      const selectedTest = getSelectedTest();
      if (!selectedTest) {
        return;
      }
      const version = getVersionById(selectedTest, state.selectedConfigVersionId);
      if (!version) {
        return;
      }
      version.name = event.target.value.trim() || version.name;
      saveState();
      renderConfig();
      renderTestsList();
    });
  }

  if (facilitatedVersionSelect) {
    facilitatedVersionSelect.addEventListener("change", (event) => {
      const selectedTest = getSelectedTest();
      if (!selectedTest) {
        return;
      }
      selectedTest.facilitatedVersionId = event.target.value;
      saveState();
      renderTestTable();
    });
  }

  if (addVersionBtn) {
    addVersionBtn.addEventListener("click", () => {
      const selectedTest = getSelectedTest();
      if (!selectedTest) {
        return;
      }
      const baseVersion = getVersionById(
        selectedTest,
        state.selectedConfigVersionId
      );
      const newVersion = createVersionFrom(baseVersion, selectedTest);
      selectedTest.versions.push(newVersion);
      selectedTest.facilitatedVersionId =
        selectedTest.facilitatedVersionId ?? newVersion.id;
      state.selectedConfigVersionId = newVersion.id;
      state.selectedTestVersionId = newVersion.id;
      saveState();
      renderConfig();
      renderTestTable();
    });
  }

  if (testTitleInput) {
    testTitleInput.addEventListener("input", (event) => {
      const selectedTest = getSelectedTest();
      if (!selectedTest) {
        return;
      }
      selectedTest.title = event.target.value;
      saveState();
      renderTestsList();
      renderClassDetail();
    });
  }

  // Dialog elementi
  const newTestDialog = document.getElementById("newTestDialog");
  const newTestForm = document.getElementById("newTestForm");
  const newTestNameInput = document.getElementById("newTestNameInput");
  const newTestSubjectInput = document.getElementById("newTestSubjectInput");
  const cancelNewTestBtn = document.getElementById("cancelNewTestBtn");

  addTestBtn.addEventListener("click", () => {
    newTestNameInput.value = "";
    newTestSubjectInput.value = "";
    const newTestCategoryInputEl = document.getElementById("newTestCategoryInput");
    if (newTestCategoryInputEl) newTestCategoryInputEl.value = "";
    _selectedArchivedTestTemplate = null;
    setDuplicateFromHint(null);
    refreshArchivedTestPicker();
    refreshNewTestClassesField();
    refreshSuggestions();
    newTestDialog.showModal();
  });

  cancelNewTestBtn.addEventListener("click", () => {
    setDuplicateFromHint(null);
    newTestDialog.close();
  });

  // ── Settings dialog ──────────────────────────────────────────────────────
  const testsSettingsBtn    = document.getElementById("testsSettingsBtn");
  const testsSettingsDialog = document.getElementById("testsSettingsDialog");
  const closeSettingsBtn    = document.getElementById("closeSettingsBtn");

  if (testsSettingsBtn && testsSettingsDialog) {
    testsSettingsBtn.addEventListener("click", () => {
      renderSettingsDialog();
      testsSettingsDialog.showModal();
    });
  }

  if (closeSettingsBtn) {
    closeSettingsBtn.addEventListener("click", () => testsSettingsDialog.close());
  }

  // Tab switching inside settings dialog
  testsSettingsDialog?.querySelectorAll(".settings-tab").forEach(tab => {
    tab.addEventListener("click", () => {
      testsSettingsDialog.querySelectorAll(".settings-tab").forEach(t => t.classList.remove("active"));
      tab.classList.add("active");
      const target = tab.dataset.tab;
      testsSettingsDialog.querySelector("#settingsTabSubjects").style.display    = target === "subjects"    ? "" : "none";
      testsSettingsDialog.querySelector("#settingsTabCategories").style.display  = target === "categories"  ? "" : "none";
      testsSettingsDialog.querySelector("#settingsTabCompetencies").style.display = target === "competencies" ? "" : "none";
    });
  });

  // Gestione submit del form per nuova verifica (era erroneamente dentro createTest)
  if (newTestForm) {
    newTestForm.addEventListener("submit", (e) => {
      e.preventDefault();

      const selectedClassIds = getCheckedNewTestClassIds();
      const classesError = document.getElementById("newTestTargetClassesError");
      if (!selectedClassIds.length) {
        if (classesError) classesError.classList.add("show");
        return;
      }
      if (classesError) classesError.classList.remove("show");

      const name = newTestNameInput.value.trim() || generateTestName();
      const subject = newTestSubjectInput.value.trim();
      const newTestCategoryInput = document.getElementById("newTestCategoryInput");
      const category = newTestCategoryInput ? newTestCategoryInput.value.trim() : "";
      const newTest = _selectedArchivedTestTemplate
        ? buildTestFromTemplate(_selectedArchivedTestTemplate, name, subject, category)
        : createTest(name, subject, category);
      newTest.classIds = selectedClassIds;
      // Data di svolgimento: parte da oggi, poi si cambia classe per classe (✏️)
      newTest.classDates = Object.fromEntries(selectedClassIds.map((cid) => [cid, todayLocalISO()]));
      _selectedArchivedTestTemplate = null;
      state.tests.push(newTest);
      state.selectedTestId = newTest.id;
      state.selectedTestVersionId = newTest.versions[0]?.id ?? null;
      state.selectedConfigVersionId = newTest.versions[0]?.id ?? null;
      saveState();
      setView("tests");
      render();
      renderTestsList();
      newTestDialog.close();
    });
  }

  if (addSectionBtn) {
    addSectionBtn.addEventListener("click", () => {
      const selectedTest = getSelectedTest();
      if (!selectedTest) {
        return;
      }
      const version = getVersionById(selectedTest, state.selectedConfigVersionId);
      if (!version) {
        return;
      }
      version.sections.push(createSection());
      saveState();
      renderConfig();
      renderTestTable();
    });
  }

  exportBtn.addEventListener("click", exportCSV);
  const postitBtn = document.getElementById("postitBtn");
  if (postitBtn) postitBtn.addEventListener("click", printPostits);
  window.addEventListener("afterprint", () => {
    document.body.classList.remove("printing-postit");
    document.getElementById("postitPrintArea")?.remove();
  });
  const importBtn = document.getElementById("importBtn");
  const importFileInput = document.getElementById("importFileInput");
  if (importBtn && importFileInput) {
    importBtn.addEventListener("click", () => importFileInput.click());
    importFileInput.addEventListener("change", async () => {
      const file = importFileInput.files[0];
      importFileInput.value = "";
      if (!file) return;
      importGradesFromCSV(await file.text());
    });
  }
  if (testToRubricBtn && rubricView) {
    testToRubricBtn.addEventListener("click", () => {
      // Stesso test/versione già selezionati in Valutazione: la griglia
      // si apre già allineata, senza bisogno di riscegliere nulla.
      setView("rubric");
    });
  }

  // Listener globale per Ctrl+C / Ctrl+X / Ctrl+V / Ctrl+Z / Ctrl+Y / Canc
  // nella tabella voti. Vale anche quando il focus NON è in una cella (es. dopo
  // aver cliccato un'intestazione di colonna/riga o il cestino di una sezione),
  // ma non dentro altri campi di testo della pagina (dialog, filtri…): lì
  // restano le scorciatoie normali del browser.
  document.addEventListener("keydown", (event) => {
    if (!testView.classList.contains("active")) return;
    if (document.querySelector("dialog[open]")) return;
    const activeEl = document.activeElement;
    const inTable = Boolean(activeEl && gradeTable.contains(activeEl));
    if (!inTable && isEditableField(activeEl)) return;

    const mod = event.ctrlKey || event.metaKey;
    const key = event.key.toLowerCase();
    const hasSelection = selectionState.selectedInputs.size > 0;

    if (mod && key === "c") {
      if (hasSelection) {
        event.preventDefault();
        copySelectedCells();
      }
    } else if (mod && key === "x") {
      if (hasSelection) {
        event.preventDefault();
        copySelectedCells();
        clearSelectedCells();
      }
    } else if (mod && key === "v") {
      if (selectionState.clipboard !== null && (hasSelection || isScoreInput(activeEl))) {
        event.preventDefault();
        pasteSelectedCells(isScoreInput(activeEl) ? activeEl : null);
      }
    } else if (mod && !event.shiftKey && key === "z") {
      event.preventDefault();
      performUndo();
    } else if (mod && (key === "y" || (event.shiftKey && key === "z"))) {
      event.preventDefault();
      performRedo();
    } else if (!mod && (key === "delete" || key === "backspace")) {
      // Più celle selezionate (o riga/colonna intera) → svuotale tutte, come
      // Excel. Con una sola cella in modifica il tasto fa il suo lavoro normale.
      if (selectionState.selectedInputs.size > 1 || (hasSelection && !isScoreInput(activeEl))) {
        event.preventDefault();
        clearSelectedCells();
      }
    } else if (key === "escape" && hasSelection) {
      clearSelection();
    }
  });

  // Listener dialog commento
  const commentDialog   = document.getElementById("commentDialog");
  const commentTextarea = document.getElementById("commentTextarea");
  const commentSaveBtn  = document.getElementById("commentSaveBtn");
  const commentDeleteBtn = document.getElementById("commentDeleteBtn");
  const commentCancelBtn = document.getElementById("commentCancelBtn");

  commentSaveBtn.addEventListener("click", () => {
    if (!commentModalContext) return;
    const { trigger } = commentModalContext;
    const text = commentTextarea.value.trim();
    let categoryChanged = false;
    if (commentModalContext.type === "header") {
      const { obj, key, isSubsectionCategory } = commentModalContext;
      obj[key] = text || null;
      if (isSubsectionCategory) {
        const newCategory = document.getElementById("commentCategorySelect").value;
        categoryChanged = obj.category !== newCategory;
        obj.category = newCategory;
        // Una categoria data alla sezione vale per tutte le sue sottosezioni
        if (Array.isArray(obj.subsections)) {
          obj.subsections.forEach((sub) => {
            if ((sub.category || "") !== newCategory) categoryChanged = true;
            sub.category = newCategory;
          });
        }
      }
    } else {
      const { student, testId, sectionId, subsectionId } = commentModalContext;
      const key = subsectionId ?? "direct";
      ensureScoreStore(student, testId, sectionId);
      if (!student.scores[testId][sectionId].comments) student.scores[testId][sectionId].comments = {};
      student.scores[testId][sectionId].comments[key] = text || null;
    }
    if (trigger._commentRefresh) {
      trigger._commentRefresh();
    } else {
      trigger.classList.toggle("has-comment", Boolean(text));
      trigger.title = text || "Aggiungi commento";
    }
    // If this is a header trigger, also mark the TH so we can style the whole cell
    if (commentModalContext.type === "header") {
      const th = trigger.closest("th");
      if (th) th.classList.toggle("has-header-comment", Boolean(text));
    }
    saveState();
    commentDialog.close();
    // La categoria è mostrata come badge nell'intestazione: ridisegna la
    // tabella solo se è davvero cambiata, per non ricostruirla a ogni commento.
    if (categoryChanged) renderTestTable();
  });

  commentDeleteBtn.addEventListener("click", () => {
    if (!commentModalContext) return;
    const { trigger } = commentModalContext;
    if (commentModalContext.type === "header") {
      const { obj, key } = commentModalContext;
      obj[key] = null;
    } else {
      const { student, testId, sectionId, subsectionId } = commentModalContext;
      const key = subsectionId ?? "direct";
      if (student.scores?.[testId]?.[sectionId]?.comments) {
        student.scores[testId][sectionId].comments[key] = null;
      }
    }
    trigger.classList.remove("has-comment");
    trigger.title = "Aggiungi commento";
    if (commentModalContext.type === "header") {
      const th = trigger.closest("th");
      if (th) th.classList.remove("has-header-comment");
    }
    saveState();
    commentDialog.close();
  });

  commentCancelBtn.addEventListener("click", () => commentDialog.close());

  classStudentsTable.addEventListener("click", (event) => {
    const target = event.target.closest("button[data-test-id]");
    if (!target) {
      return;
    }
    const testId = target.dataset.testId;
    if (testId) {
      state.selectedTestId = testId;
      saveState();
      renderTestTable();
      setView("test");
    }
  });

  render();
  refreshSuggestions();
}

function render() {
  ensureClassState();
  ensureTestState();
  renderClassesList();
  renderClassDetail();
  renderTestsList();
  if (configView) {
    renderConfig();
  }
  renderTestTable();
  renderParentsView();
  if (rubricView) {
    renderRubricGrid();
  }
  updateView();
}

function setView(view) {
  state.view = view;
  saveState();
  updateView();
}

function updateView() {
  const views = [homeView, classView, testsView, testView, configView, parentsView, rubricView].filter(Boolean);
  views.forEach((view) => view.classList.remove("active"));

  if (state.view === "config" && !configView) {
    state.view = "home";
  }
  if (state.view === "rubric" && !rubricView) {
    state.view = "home";
  }

  switch (state.view) {
    case "class":
      classView.classList.add("active");
      break;
    case "tests":
      testsView.classList.add("active");
      break;
    case "test":
      testView.classList.add("active");
      // Riallinea i menu Classe/Verifica/Versione a state.selectedClassId /
      // state.selectedTestId, che potrebbero essere cambiati da un'altra vista
      // (es. Genitori) mentre eravamo altrove.
      renderTestTable();
      break;
    case "rubric":
      if (rubricView) {
        rubricView.classList.add("active");
        // Stesso motivo di "test": riallinea Verifica/Versione a quelle
        // correnti, e ricostruisce la griglia dai dati aggiornati.
        renderRubricGrid();
      } else {
        homeView.classList.add("active");
      }
      break;
    case "parents":
      if (parentsView) {
        parentsView.classList.add("active");
        // Stesso motivo: riallinea la vista Genitori sulla classe/verifica
        // correnti (es. quella su cui si stava lavorando in Valutazione),
        // invece di mostrare la selezione mostrata l'ultima volta.
        renderParentsView();
        renderParentsAccountsList();
      } else {
        homeView.classList.add("active");
      }
      break;
    case "config":
      if (configView) {
        configView.classList.add("active");
      } else {
        homeView.classList.add("active");
      }
      break;
    default:
      homeView.classList.add("active");
      break;
  }
}

function renderClassesList() {
  classList.innerHTML = "";
  state.classes.forEach((classItem) => {
    const card = document.createElement("div");
    card.classList.add("card");

    const title = document.createElement("h3");
    title.textContent = classItem.name || "Class";
    card.appendChild(title);

    const info = document.createElement("small");
    info.textContent = `${classItem.students.length} studenti`;
    card.appendChild(info);

    const openBtn = document.createElement("button");
    openBtn.classList.add("btn", "btn-secondary");
    openBtn.textContent = "Apri";
    const classColor = getClassColor(classItem.id);
    if (classColor) {
      openBtn.style.borderLeft = `5px solid ${classColor}`;
      openBtn.style.paddingLeft = "11px";
    }
    openBtn.addEventListener("click", () => {
      state.selectedClassId = classItem.id;
      saveState();
      renderClassDetail();
      setView("class");
    });
    card.appendChild(openBtn);

    const deleteBtn = document.createElement("button");
    deleteBtn.classList.add("icon-btn", "card-delete");
    deleteBtn.textContent = "×";
    deleteBtn.setAttribute("aria-label", "Elimina classe");
    deleteBtn.addEventListener("click", () => {
      if (!confirm("Eliminare questa classe?")) {
        return;
      }
      state.classes = state.classes.filter(
        (item) => item.id !== classItem.id
      );
      ensureClassState();
      saveState();
      render();
    });
    card.appendChild(deleteBtn);

    classList.appendChild(card);
  });
}

function renderClassDetail() {
  const selectedClass = getSelectedClass();
  classSelect.innerHTML = "";
  state.classes.forEach((classItem) => {
    const option = document.createElement("option");
    option.value = classItem.id;
    option.textContent = classItem.name || "Class";
    if (classItem.id === state.selectedClassId) {
      option.selected = true;
    }
    classSelect.appendChild(option);
  });

  classStudentsTable.innerHTML = "";
  if (!selectedClass) {
    return;
  }

  const thead = document.createElement("thead");
  const headerRow = document.createElement("tr");

  const studentHeader = document.createElement("th");
  studentHeader.textContent = "Studente";
  headerRow.appendChild(studentHeader);

  // Filtra i test: mostra solo quelli attivi (non archiviati) che hanno almeno un voto nella classe
  const visibleTests = state.tests.filter((test) => !test.archived && testHasGradesInClass(test, selectedClass));
  
  visibleTests.forEach((test) => {
    const th = document.createElement("th");
    let label = test.title || "Verifica";
    // Aggiungi data classe se disponibile
    const dateForClass = test.classDates?.[selectedClass.id];
    if (dateForClass) {
      label += " · " + dateForClass;
    }
    th.innerHTML = `<div>${label}</div>`;
    if (test.subject && test.subject.trim() !== "") {
      const subjectDiv = document.createElement("div");
      subjectDiv.style.cssText = "font-size:11px;color:#666;";
      subjectDiv.textContent = test.subject;
      th.appendChild(subjectDiv);
    }
    if ((test.categories || []).length > 0) {
      const catDiv = document.createElement("div");
      catDiv.style.cssText = "font-size:10px;color:#9f7aea;font-style:italic;";
      catDiv.textContent = test.categories.join(", ");
      th.appendChild(catDiv);
    }
    headerRow.appendChild(th);
  });

  const avgHeader = document.createElement("th");
  avgHeader.textContent = "Media";
  headerRow.appendChild(avgHeader);

  const actionsHeader = document.createElement("th");
  actionsHeader.textContent = "Azioni";
  headerRow.appendChild(actionsHeader);

  thead.appendChild(headerRow);
  classStudentsTable.appendChild(thead);

  const tbody = document.createElement("tbody");

  selectedClass.students.forEach((student) => {
    const row = document.createElement("tr");

    // Nome studente
    const studentCell = document.createElement("td");
    studentCell.classList.add("student-cell");
    const nameInput = document.createElement("input");
    nameInput.type = "text";
    nameInput.value = student.name || "";
    nameInput.addEventListener("change", (event) => {
      student.name = event.target.value.trim() || "Student";
      saveState();
      renderClassDetail();
    });
    studentCell.appendChild(nameInput);
    if (typeof pdpStar === "function") studentCell.appendChild(pdpStar(student, true)); // sempre: qui si aggiungono i codici (pdp.js)
    row.appendChild(studentCell);

    visibleTests.forEach((test) => {
      const score = getFinalScore(student, test);
      const cell = document.createElement("td");
      const btn = document.createElement("button");
      btn.classList.add("grade-link");
      btn.dataset.testId = test.id;
      btn.textContent = formatScore(score);
      cell.appendChild(btn);
      // "F" = per questa verifica ha ricevuto la versione facilitata
      if (isStudentFacilitated(student, test)) {
        const mark = document.createElement("span");
        mark.className = "facilitated-mark";
        mark.textContent = "F";
        mark.title = "Ha ricevuto la verifica facilitata";
        cell.appendChild(mark);
      }
      row.appendChild(cell);
    });

    const avgCell = document.createElement("td");
    const avgScore = getStudentAverage(student);
    avgCell.textContent = formatScore(avgScore);
    if (isLowGrade(avgScore)) {
      avgCell.classList.add("low-grade");
    }
    row.appendChild(avgCell);

    const actionsCell = document.createElement("td");
    const deleteBtn = document.createElement("button");
    deleteBtn.classList.add("btn", "btn-danger", "btn-small");
    deleteBtn.textContent = "Elimina";
    deleteBtn.addEventListener("click", () => {
      selectedClass.students = selectedClass.students.filter(
        (item) => item.id !== student.id
      );
      saveState();
      renderClassDetail();
    });
    actionsCell.appendChild(deleteBtn);
    row.appendChild(actionsCell);

    tbody.appendChild(row);
  });

  classStudentsTable.appendChild(tbody);
}

// _archivedTestsPanelOpen è dichiarata in cima al file (prima di init()).

/**
 * Costruisce (o ricostruisce) lo spazio dedicato alle verifiche archiviate:
 * un pannello a comparsa, chiuso di default, che si apre solo su richiesta.
 * Se non ci sono verifiche archiviate lo spazio non viene mostrato.
 */
function renderArchivedTestsPanel() {
  const existing = document.getElementById("archivedTestsPanelWrap");
  if (existing) existing.remove();

  const archived = state.tests
    .filter(t => t.archived)
    .sort((a, b) => (b.archivedAt || "").localeCompare(a.archivedAt || ""));

  if (!archived.length) return;

  const wrap = document.createElement("div");
  wrap.id = "archivedTestsPanelWrap";
  wrap.className = "archived-tests-panel-wrap";

  const toggleBtn = document.createElement("button");
  toggleBtn.type = "button";
  toggleBtn.className = "archived-tests-toggle-btn";
  const updateToggleLabel = () => {
    toggleBtn.textContent = `📦 Verifiche archiviate (${archived.length}) ${_archivedTestsPanelOpen ? "▲" : "▾"}`;
  };
  updateToggleLabel();

  const content = document.createElement("div");
  content.className = "archived-tests-content" + (_archivedTestsPanelOpen ? " open" : "");

  archived.forEach(test => {
    const row = document.createElement("div");
    row.className = "archived-test-row-item";

    const info = document.createElement("div");
    info.className = "archived-test-row-info";
    const titleEl = document.createElement("strong");
    titleEl.textContent = test.title || "Verifica";
    info.appendChild(titleEl);

    const metaParts = [];
    if (test.subject) metaParts.push(test.subject);
    const clsNames = (test.classIds || [])
      .map(cid => state.classes.find(c => c.id === cid)?.name)
      .filter(Boolean);
    if (clsNames.length) metaParts.push(clsNames.join(", "));
    if (metaParts.length) {
      const metaEl = document.createElement("small");
      metaEl.textContent = metaParts.join(" · ");
      info.appendChild(metaEl);
    }
    row.appendChild(info);

    const rowActions = document.createElement("div");
    rowActions.className = "archived-test-row-actions";

    const duplicateBtn = document.createElement("button");
    duplicateBtn.type = "button";
    duplicateBtn.className = "btn btn-secondary btn-small";
    duplicateBtn.textContent = "📋 Duplica";
    duplicateBtn.title = "Crea una nuova verifica con la stessa struttura (sezioni, pesi, versioni), senza voti né classi: utile per riusarla con le classi di quest'anno";
    duplicateBtn.addEventListener("click", () => duplicateArchivedTest(test));
    rowActions.appendChild(duplicateBtn);

    const restoreBtn = document.createElement("button");
    restoreBtn.type = "button";
    restoreBtn.className = "btn btn-secondary btn-small";
    restoreBtn.textContent = "↩️ Ripristina";
    restoreBtn.title = "Riporta questa verifica tra quelle attive";
    restoreBtn.addEventListener("click", () => setTestArchived(test, false));
    rowActions.appendChild(restoreBtn);

    const deleteBtn = document.createElement("button");
    deleteBtn.type = "button";
    deleteBtn.className = "icon-btn";
    deleteBtn.style.cssText = "width:26px;height:26px;font-size:14px;";
    deleteBtn.textContent = "×";
    deleteBtn.setAttribute("aria-label", "Elimina definitivamente");
    deleteBtn.title = "Elimina definitivamente";
    deleteBtn.addEventListener("click", () => {
      if (!confirm(`Eliminare definitivamente la verifica "${test.title}"? Tutti i voti andranno persi.`)) return;
      state.tests = state.tests.filter(t => t.id !== test.id);
      saveState();
      renderTestsList();
      renderTestTable();
    });
    rowActions.appendChild(deleteBtn);

    row.appendChild(rowActions);
    content.appendChild(row);
  });

  toggleBtn.addEventListener("click", () => {
    _archivedTestsPanelOpen = !_archivedTestsPanelOpen;
    content.classList.toggle("open", _archivedTestsPanelOpen);
    updateToggleLabel();
  });

  wrap.appendChild(toggleBtn);
  wrap.appendChild(content);
  testsList.parentElement.insertBefore(wrap, testsList);
}

function renderTestsList() {
  testsList.innerHTML = "";
  state.tests.forEach(ensureTestMeta);

  // ── Spazio dedicato "Verifiche archiviate" (si apre volontariamente) ──────
  // Le verifiche archiviate non compaiono mai nella lista/filtri qui sotto.
  renderArchivedTestsPanel();
  const activeTests = state.tests.filter(t => !t.archived);

  // ── Valori unici per i filtri ────────────────────────────────────────────
  const allSubjects    = [...new Set(activeTests.map(t => t.subject).filter(Boolean))].sort();
  const allCategories  = [...new Set(activeTests.flatMap(t => t.categories || []).filter(Boolean))].sort();

  const filterClass    = document.getElementById("filterClass")?.value    || "";
  const filterSubject  = document.getElementById("filterSubject")?.value  || "";
  const filterCategory = document.getElementById("filterCategory")?.value || "";

  // ── Barra filtri ─────────────────────────────────────────────────────────
  const existingBar = document.getElementById("testsFilterBar");
  if (existingBar) existingBar.remove();

  const bar = document.createElement("div");
  bar.id = "testsFilterBar";
  bar.className = "filter-bar";
  bar.innerHTML = `
    <span class="filter-bar-label">🔍 Filtra:</span>
    <select id="filterClass">
      <option value="">Tutte le classi</option>
      ${state.classes.map(c => `<option value="${c.id}" ${filterClass===c.id?"selected":""}>${c.name}</option>`).join("")}
    </select>
    <select id="filterSubject">
      <option value="">Tutte le materie</option>
      ${allSubjects.map(s => `<option value="${s}" ${filterSubject===s?"selected":""}>${s}</option>`).join("")}
    </select>
    <select id="filterCategory">
      <option value="">Tutte le categorie</option>
      ${allCategories.map(c => `<option value="${c}" ${filterCategory===c?"selected":""}>${c}</option>`).join("")}
    </select>
    <button class="btn btn-secondary btn-small" id="clearFiltersBtn">✕ Reset</button>
  `;
  testsList.parentElement.insertBefore(bar, testsList);
  bar.querySelectorAll("select").forEach(sel => sel.addEventListener("change", renderTestsList));
  bar.querySelector("#clearFiltersBtn").addEventListener("click", () => {
    bar.querySelectorAll("select").forEach(s => s.value = "");
    renderTestsList();
  });

  // ── Filtro ────────────────────────────────────────────────────────────────
  const filtered = activeTests.filter(test => {
    if (filterSubject  && test.subject !== filterSubject)  return false;
    if (filterCategory && !(test.categories || []).includes(filterCategory)) return false;
    if (filterClass    && !test.classIds.includes(filterClass)) return false;
    return true;
  });

  if (!filtered.length) {
    testsList.innerHTML = `<p style="color:#888;padding:12px;">Nessuna verifica corrisponde ai filtri.</p>`;
    return;
  }

  // ── Render card ───────────────────────────────────────────────────────────
  filtered.forEach((test) => {
    ensureTestVersions(test);
    const card = document.createElement("div");
    card.classList.add("card");

    // ── Striscia colori classi in cima alla card ──────────────────────────
    const classColors = (test.classIds || [])
      .map(cid => getClassColor(cid))
      .filter(Boolean);
    if (classColors.length === 1) {
      card.style.borderTop = `5px solid ${classColors[0]}`;
    } else if (classColors.length > 1) {
      const segments = classColors.map((c, i) => {
        const pct = 100 / classColors.length;
        return `${c} ${i * pct}% ${(i + 1) * pct}%`;
      });
      card.style.borderTop = "5px solid transparent";
      card.style.backgroundImage = `linear-gradient(90deg, ${segments.join(", ")})`;
      card.style.backgroundSize = "100% 5px";
      card.style.backgroundRepeat = "no-repeat";
      card.style.backgroundPosition = "0 0";
      // Senza queste due proprietà il gradiente si ancora al padding-box (di
      // default), cioè "dentro" il bordo trasparente: risultato, un vuoto
      // nell'angolo in alto a sinistra dove il bordo arrotondato non viene
      // coperto. Allineandolo al border-box combacia perfettamente col
      // bordo, proprio come nel caso a un solo colore.
      card.style.backgroundOrigin = "border-box";
      card.style.backgroundClip = "border-box";
    }

    // Titolo (read-only, modificabile nel pannello)
    const titleEl = document.createElement("h3");
    titleEl.textContent = test.title || "Verifica";
    titleEl.style.cssText = "margin-bottom:6px;";
    card.appendChild(titleEl);

    // Materia + Categorie
    const metaRow = document.createElement("div");
    metaRow.style.cssText = "display:flex;flex-wrap:wrap;gap:6px;margin-bottom:6px;align-items:center;";
    if (test.subject) {
      const sub = document.createElement("span");
      sub.className = "test-meta-chip test-subject-chip";
      sub.textContent = "📚 " + test.subject;
      metaRow.appendChild(sub);
    }
    (test.categories || []).forEach(cat => {
      const chip = document.createElement("span");
      chip.className = "test-meta-chip test-category-chip";
      chip.textContent = "🏷️ " + cat;
      metaRow.appendChild(chip);
    });
    if (metaRow.children.length) card.appendChild(metaRow);

    // Classi + date
    if (test.classIds.length > 0) {
      const classRow = document.createElement("div");
      classRow.style.cssText = "display:flex;flex-wrap:wrap;gap:5px;margin-bottom:8px;";
      test.classIds.forEach(cid => {
        const cls = state.classes.find(c => c.id === cid);
        if (!cls) return;
        const date = test.classDates[cid] || "";
        const chip = document.createElement("span");
        chip.className = "class-date-chip";
        const clsColor = getClassColor(cid);
        if (clsColor) {
          chip.style.background = clsColor + "33"; // ~20% opacità
          chip.style.border = `1px solid ${clsColor}`;
          chip.style.borderLeft = `3px solid ${clsColor}`;
          chip.style.color = getReadableTextColor(clsColor);
        }
        chip.textContent = cls.name + (date ? " · " + date : "");
        classRow.appendChild(chip);
      });
      if (classRow.children.length) card.appendChild(classRow);
    }

    const info = document.createElement("small");
    info.textContent = `${getDefaultVersion(test)?.sections.length ?? 0} sezioni`;
    info.style.color = "#888";
    card.appendChild(info);

    // ── Pannello "Modifica dettagli" (attivato da un'icona affiancata a Valuta) ──
    const detailsToggle = document.createElement("button");
    detailsToggle.type = "button";
    detailsToggle.className = "icon-btn test-edit-btn";
    detailsToggle.textContent = "✏️";
    detailsToggle.title = "Modifica dettagli";
    detailsToggle.setAttribute("aria-label", "Modifica dettagli");

    const detailsPanel = document.createElement("div");
    detailsPanel.className = "test-details-panel";
    detailsPanel.style.display = "none";

    // Costruiamo il pannello in JS (no innerHTML con dati user per sicurezza)
    const makeField = (labelText, child) => {
      const wrap = document.createElement("div");
      wrap.className = "field";
      wrap.style.marginTop = "10px";
      const lbl = document.createElement("label");
      lbl.textContent = labelText;
      wrap.appendChild(lbl);
      wrap.appendChild(child);
      return wrap;
    };

    // — Nome verifica —
    const nameInput = document.createElement("input");
    nameInput.type = "text";
    nameInput.value = test.title || "";
    nameInput.placeholder = "Nome della verifica";
    detailsPanel.appendChild(makeField("Nome verifica", nameInput));

    // — Materia —
    const subjectInput = document.createElement("input");
    subjectInput.type = "text";
    subjectInput.value = test.subject || "";
    subjectInput.placeholder = "es. English, Storia…";
    detailsPanel.appendChild(makeField("Materia", subjectInput));

    // — Categorie (tag) —
    const catField = document.createElement("div");
    catField.className = "field";
    catField.style.marginTop = "10px";
    const catLabel = document.createElement("label");
    catLabel.textContent = "Categorie";
    catField.appendChild(catLabel);

    const tagBox = document.createElement("div");
    tagBox.className = "tag-box";

    const renderTags = () => {
      tagBox.innerHTML = "";
      (test.categories || []).forEach((cat, idx) => {
        const chip = document.createElement("span");
        chip.className = "tag-chip";
        chip.innerHTML = `${cat} <button class="tag-remove" data-idx="${idx}" title="Rimuovi">×</button>`;
        tagBox.appendChild(chip);
      });
      // Input per aggiungere tag
      const addWrap = document.createElement("div");
      addWrap.style.cssText = "display:flex;gap:6px;margin-top:6px;";
      const tagInput = document.createElement("input");
      tagInput.type = "text";
      tagInput.placeholder = "Aggiungi categoria…";
      tagInput.style.cssText = "flex:1;padding:5px 9px;border-radius:7px;border:1.5px solid #e2b4c8;font-size:.88em;";
      const addBtn = document.createElement("button");
      addBtn.type = "button";
      addBtn.className = "btn btn-secondary btn-small";
      addBtn.textContent = "+ Aggiungi";
      addBtn.style.fontSize = ".82em";
      const doAdd = () => {
        const val = tagInput.value.trim();
        if (val && !test.categories.includes(val)) {
          test.categories.push(val);
          renderTags();
        }
        tagInput.value = "";
      };
      addBtn.addEventListener("click", doAdd);
      tagInput.addEventListener("keydown", e => { if (e.key === "Enter") { e.preventDefault(); doAdd(); } });
      addWrap.appendChild(tagInput);
      addWrap.appendChild(addBtn);
      tagBox.appendChild(addWrap);

      // Rimozione tag via ×
      tagBox.querySelectorAll(".tag-remove").forEach(btn => {
        btn.addEventListener("click", () => {
          test.categories.splice(parseInt(btn.dataset.idx), 1);
          renderTags();
        });
      });
    };
    renderTags();
    catField.appendChild(tagBox);
    detailsPanel.appendChild(catField);

    // — Classi + date —
    const clsField = document.createElement("div");
    clsField.className = "field";
    clsField.style.marginTop = "10px";
    const clsLabel = document.createElement("label");
    clsLabel.textContent = "Classi che svolgono questa verifica";
    clsField.appendChild(clsLabel);
    const clsList = document.createElement("div");
    clsList.className = "class-check-list";
    state.classes.forEach(c => {
      const row = document.createElement("label");
      row.className = "class-check-row";
      const chk = document.createElement("input");
      chk.type = "checkbox";
      chk.className = "cls-check";
      chk.dataset.classId = c.id;
      chk.checked = test.classIds.includes(c.id);
      const clsColor = getClassColor(c.id);
      if (clsColor) chk.style.accentColor = clsColor;
      const nameSp = document.createElement("span");
      nameSp.style.cssText = "display:inline-flex;align-items:center;gap:6px;";
      if (clsColor) {
        const dot = document.createElement("span");
        dot.className = "class-color-dot";
        dot.style.background = clsColor;
        nameSp.appendChild(dot);
      }
      nameSp.appendChild(document.createTextNode(c.name));
      const dateIn = document.createElement("input");
      dateIn.type = "date";
      dateIn.className = "cls-date";
      dateIn.dataset.classId = c.id;
      dateIn.value = test.classDates[c.id] || "";
      dateIn.disabled = !chk.checked;
      dateIn.style.cssText = "margin-left:8px;font-size:.85em;border:1px solid #ddd;border-radius:6px;padding:2px 6px;";
      chk.addEventListener("change", () => {
        dateIn.disabled = !chk.checked;
        // Classe aggiunta ora: proponi oggi (modificabile prima di salvare)
        if (chk.checked && !dateIn.value) dateIn.value = todayLocalISO();
      });
      row.appendChild(chk);
      row.appendChild(nameSp);
      row.appendChild(dateIn);
      clsList.appendChild(row);
    });
    clsField.appendChild(clsList);
    detailsPanel.appendChild(clsField);

    // — Salva —
    const saveBtn = document.createElement("button");
    saveBtn.className = "btn btn-primary btn-small";
    saveBtn.style.marginTop = "10px";
    saveBtn.textContent = "💾 Salva dettagli";
    saveBtn.addEventListener("click", () => {
      // Nome + Materia
      test.title   = nameInput.value.trim()   || test.title;
      test.subject = subjectInput.value.trim();
      // Classi + date (categories già aggiornate live)
      test.classIds = [];
      clsList.querySelectorAll(".cls-check").forEach(chk => {
        if (chk.checked) {
          const cid = chk.dataset.classId;
          test.classIds.push(cid);
          const di = clsList.querySelector(`.cls-date[data-class-id="${cid}"]`);
          if (di?.value) test.classDates[cid] = di.value;
          else delete test.classDates[cid];
        }
      });
      Object.keys(test.classDates).forEach(cid => {
        if (!test.classIds.includes(cid)) delete test.classDates[cid];
      });
      saveState();
      renderTestsList();
    });
    detailsPanel.appendChild(saveBtn);

    detailsToggle.addEventListener("click", () => {
      const open = detailsPanel.style.display === "block";
      detailsPanel.style.display = open ? "none" : "block";
      detailsToggle.textContent = open ? "✏️" : "▲";
      detailsToggle.title = open ? "Modifica dettagli" : "Chiudi";
      detailsToggle.setAttribute("aria-label", open ? "Modifica dettagli" : "Chiudi");
      detailsToggle.classList.toggle("open", !open);
    });

    // ── Azioni principali (matita + Valuta affiancate, poi Configura/Archivia) ──
    const actions = document.createElement("div");
    actions.classList.add("panel-actions", "test-card-actions");

    actions.appendChild(detailsToggle);

    const evalBtn = document.createElement("button");
    evalBtn.classList.add("btn", "btn-secondary");
    evalBtn.textContent = "Valuta";
    evalBtn.addEventListener("click", () => {
      state.selectedTestId = test.id;
      alignSelectedClassToTest(test.id);
      saveState();
      renderTestTable();
      setView("test");
    });
    actions.appendChild(evalBtn);

    if (rubricView) {
      const rubricBtn = document.createElement("button");
      rubricBtn.type = "button";
      rubricBtn.classList.add("icon-btn", "btn-secondary");
      rubricBtn.textContent = "📐";
      rubricBtn.title = "Crea o stampa la griglia di valutazione di questa verifica";
      rubricBtn.addEventListener("click", () => {
        state.selectedTestId = test.id;
        ensureVersionSelections();
        saveState();
        setView("rubric");
      });
      actions.appendChild(rubricBtn);
    }

    if (configView) {
      const configBtn = document.createElement("button");
      configBtn.classList.add("btn", "btn-secondary");
      configBtn.textContent = "Configura";
      configBtn.addEventListener("click", () => {
        state.selectedTestId = test.id;
        saveState();
        renderConfig();
        setView("config");
      });
      actions.appendChild(configBtn);
    }

    const archiveBtn = document.createElement("button");
    archiveBtn.type = "button";
    archiveBtn.classList.add("icon-btn", "test-archive-btn");
    archiveBtn.textContent = "📦";
    archiveBtn.title = "Archivia";
    archiveBtn.setAttribute("aria-label", "Archivia verifica");
    archiveBtn.addEventListener("click", () => setTestArchived(test, true));
    actions.appendChild(archiveBtn);

    card.appendChild(actions);
    card.appendChild(detailsPanel);

    const deleteBtn = document.createElement("button");
    deleteBtn.classList.add("icon-btn", "card-delete");
    deleteBtn.textContent = "×";
    deleteBtn.setAttribute("aria-label", "Elimina verifica");
    deleteBtn.addEventListener("click", () => {
      if (!confirm(`Eliminare la verifica "${test.title}"? Tutti i voti andranno persi.`)) return;
      state.tests = state.tests.filter(t => t.id !== test.id);
      saveState();
      renderTestsList();
      renderTestTable();
    });
    card.appendChild(deleteBtn);

    testsList.appendChild(card);
  });
}

function renderConfig() {
  if (!configView || !configTestSelect || !configVersionSelect || !sectionsContainer) {
    return;
  }
  const selectedTest = getSelectedTest();
  configTestSelect.innerHTML = "";
  state.tests.forEach((test) => {
    const option = document.createElement("option");
    option.value = test.id;
    option.textContent = test.title || "Verifica";
    if (test.id === state.selectedTestId) {
      option.selected = true;
    }
    configTestSelect.appendChild(option);
  });

  testTitleInput.value = selectedTest?.title || "";

  configVersionSelect.innerHTML = "";
  facilitatedVersionSelect.innerHTML = "";
  versionNameInput.value = "";

  if (!selectedTest) {
    sectionsContainer.innerHTML = "";
    return;
  }

  ensureTestVersions(selectedTest);
  ensureVersionSelections();

  selectedTest.versions.forEach((version) => {
    const option = document.createElement("option");
    option.value = version.id;
    option.textContent = version.name || "Versione";
    if (version.id === state.selectedConfigVersionId) {
      option.selected = true;
    }
    configVersionSelect.appendChild(option);

    const facilitatedOption = document.createElement("option");
    facilitatedOption.value = version.id;
    facilitatedOption.textContent = version.name || "Versione";
    if (version.id === selectedTest.facilitatedVersionId) {
      facilitatedOption.selected = true;
    }
    facilitatedVersionSelect.appendChild(facilitatedOption);
  });

  const activeVersion = getVersionById(
    selectedTest,
    state.selectedConfigVersionId
  );
  versionNameInput.value = activeVersion?.name || "";
  renderSections(activeVersion);
}

// ============================================================
//  SETTINGS DIALOG
// ============================================================
function renderSettingsDialog() {
  if (!state.settings) {
    state.settings = { subjects: [], categories: [], subsectionCategories: [...DEFAULT_SUBSECTION_CATEGORIES], classColors: {} };
  }

  // ── Materie ──────────────────────────────────────────────
  const subjectsList = document.getElementById("subjectsList");
  const newSubjectInput = document.getElementById("newSubjectInput");
  const addSubjectBtn = document.getElementById("addSubjectBtn");

  function renderSubjectsList() {
    subjectsList.innerHTML = "";
    state.settings.subjects.forEach((s, i) => {
      const li = document.createElement("li");
      li.className = "settings-list-item";
      const span = document.createElement("span");
      span.textContent = s;
      const del = document.createElement("button");
      del.className = "icon-btn settings-list-remove";
      del.textContent = "×";
      del.title = "Rimuovi";
      del.addEventListener("click", () => {
        state.settings.subjects.splice(i, 1);
        saveState();
        renderSubjectsList();
        refreshSuggestions();
      });
      li.appendChild(span);
      li.appendChild(del);
      subjectsList.appendChild(li);
    });
  }

  const doAddSubject = () => {
    // Rilegge l'input dal DOM al momento del click: quello catturato qui sopra
    // in chiusura viene sostituito (vedi clone sotto, per evitare listener
    // duplicati a ogni apertura del dialog) e resterebbe sempre vuoto.
    const inputEl = document.getElementById("newSubjectInput");
    const val = inputEl.value.trim();
    if (!val || state.settings.subjects.includes(val)) return;
    state.settings.subjects.push(val);
    inputEl.value = "";
    saveState();
    renderSubjectsList();
    refreshSuggestions();
  };
  // Remove old listeners by cloning
  const newSubjectInputClone = newSubjectInput.cloneNode(true);
  newSubjectInput.replaceWith(newSubjectInputClone);
  const addSubjectBtnClone = addSubjectBtn.cloneNode(true);
  addSubjectBtn.replaceWith(addSubjectBtnClone);
  document.getElementById("newSubjectInput").addEventListener("keydown", e => { if (e.key === "Enter") { e.preventDefault(); doAddSubject(); } });
  document.getElementById("addSubjectBtn").addEventListener("click", doAddSubject);
  renderSubjectsList();

  // ── Categorie ─────────────────────────────────────────────
  const categoriesList = document.getElementById("categoriesList");
  const newCategoryInput = document.getElementById("newCategoryInput");
  const addCategoryBtn = document.getElementById("addCategoryBtn");

  function renderCategoriesList() {
    categoriesList.innerHTML = "";
    state.settings.categories.forEach((c, i) => {
      const li = document.createElement("li");
      li.className = "settings-list-item";
      const span = document.createElement("span");
      span.textContent = c;
      const del = document.createElement("button");
      del.className = "icon-btn settings-list-remove";
      del.textContent = "×";
      del.title = "Rimuovi";
      del.addEventListener("click", () => {
        state.settings.categories.splice(i, 1);
        saveState();
        renderCategoriesList();
        refreshSuggestions();
      });
      li.appendChild(span);
      li.appendChild(del);
      categoriesList.appendChild(li);
    });
  }

  const doAddCategory = () => {
    const inputEl = document.getElementById("newCategoryInput");
    const val = inputEl.value.trim();
    if (!val || state.settings.categories.includes(val)) return;
    state.settings.categories.push(val);
    inputEl.value = "";
    saveState();
    renderCategoriesList();
    refreshSuggestions();
  };
  const newCategoryInputClone = newCategoryInput.cloneNode(true);
  newCategoryInput.replaceWith(newCategoryInputClone);
  const addCategoryBtnClone = addCategoryBtn.cloneNode(true);
  addCategoryBtn.replaceWith(addCategoryBtnClone);
  document.getElementById("newCategoryInput").addEventListener("keydown", e => { if (e.key === "Enter") { e.preventDefault(); doAddCategory(); } });
  document.getElementById("addCategoryBtn").addEventListener("click", doAddCategory);
  renderCategoriesList();

  // ── Competenze (categorie delle subsection) ────────────────
  if (!Array.isArray(state.settings.subsectionCategories)) {
    state.settings.subsectionCategories = [...DEFAULT_SUBSECTION_CATEGORIES];
  }
  const competenciesList = document.getElementById("competenciesList");
  const newCompetencyInput = document.getElementById("newCompetencyInput");
  const addCompetencyBtn = document.getElementById("addCompetencyBtn");

  function renderCompetenciesList() {
    competenciesList.innerHTML = "";
    state.settings.subsectionCategories.forEach((c, i) => {
      const li = document.createElement("li");
      li.className = "settings-list-item";
      const span = document.createElement("span");
      span.textContent = c;
      const del = document.createElement("button");
      del.className = "icon-btn settings-list-remove";
      del.textContent = "×";
      del.title = "Rimuovi (le subsection già taggate con questa competenza la mantengono comunque)";
      del.addEventListener("click", () => {
        state.settings.subsectionCategories.splice(i, 1);
        saveState();
        renderCompetenciesList();
        renderTestTable();
      });
      li.appendChild(span);
      li.appendChild(del);
      competenciesList.appendChild(li);
    });
  }

  const doAddCompetency = () => {
    const inputEl = document.getElementById("newCompetencyInput");
    const val = inputEl.value.trim();
    if (!val || state.settings.subsectionCategories.includes(val)) return;
    state.settings.subsectionCategories.push(val);
    inputEl.value = "";
    saveState();
    renderCompetenciesList();
  };
  const newCompetencyInputClone = newCompetencyInput.cloneNode(true);
  newCompetencyInput.replaceWith(newCompetencyInputClone);
  const addCompetencyBtnClone = addCompetencyBtn.cloneNode(true);
  addCompetencyBtn.replaceWith(addCompetencyBtnClone);
  document.getElementById("newCompetencyInput").addEventListener("keydown", e => { if (e.key === "Enter") { e.preventDefault(); doAddCompetency(); } });
  document.getElementById("addCompetencyBtn").addEventListener("click", doAddCompetency);
  renderCompetenciesList();
}

/** Aggiorna i <datalist> nel dialog "Nuova verifica" con i dati da settings */
function refreshSuggestions() {
  const subjDl = document.getElementById("subjectsSuggestions");
  const catDl  = document.getElementById("categoriesSuggestions");
  if (!state.settings) return;
  if (subjDl) {
    subjDl.innerHTML = "";
    state.settings.subjects.forEach(s => {
      const opt = document.createElement("option");
      opt.value = s;
      subjDl.appendChild(opt);
    });
  }
  if (catDl) {
    catDl.innerHTML = "";
    state.settings.categories.forEach(c => {
      const opt = document.createElement("option");
      opt.value = c;
      catDl.appendChild(opt);
    });
  }
}

function renderSections(version) {
  sectionsContainer.innerHTML = "";

  if (!version) {
    return;
  }

  let draggedSection = null;

  version.sections.forEach((section) => {
    const card = sectionTemplate.content.firstElementChild.cloneNode(true);
    const nameInput = card.querySelector(".section-name");
    const subsectionsContainer = card.querySelector(".subsections");

    nameInput.value = section.name;

    nameInput.addEventListener("change", (event) => {
      section.name = event.target.value;
      saveState();
      renderConfig();
      renderTestTable();
    });

    // Drag and drop events
    card.addEventListener("dragstart", (event) => {
      draggedSection = section;
      card.classList.add("dragging");
      event.dataTransfer.effectAllowed = "move";
    });

    card.addEventListener("dragend", () => {
      card.classList.remove("dragging");
      // Remove drag-over styling from all cards
      document.querySelectorAll(".section-card").forEach((c) => {
        c.classList.remove("drag-over");
      });
      draggedSection = null;
    });

    card.addEventListener("dragover", (event) => {
      event.preventDefault();
      event.dataTransfer.dropEffect = "move";
      if (draggedSection && draggedSection.id !== section.id) {
        card.classList.add("drag-over");
      }
    });

    card.addEventListener("dragleave", () => {
      card.classList.remove("drag-over");
    });

    card.addEventListener("drop", (event) => {
      event.preventDefault();
      card.classList.remove("drag-over");
      if (draggedSection && draggedSection.id !== section.id) {
        // Find indices
        const draggedIndex = version.sections.findIndex((s) => s.id === draggedSection.id);
        const targetIndex = version.sections.findIndex((s) => s.id === section.id);
        
        if (draggedIndex !== -1 && targetIndex !== -1) {
          // Swap sections
          const temp = version.sections[draggedIndex];
          version.sections[draggedIndex] = version.sections[targetIndex];
          version.sections[targetIndex] = temp;
          
          saveState();
          renderConfig();
          renderTestTable();
        }
      }
    });

    card.querySelector(".remove-section").addEventListener("click", () => {
      if (!confirm(`Eliminare la sezione "${section.name || "senza nome"}"? Verranno cancellati per sempre tutti i voti già inseriti in questa sezione, per TUTTI gli alunni di TUTTE le classi che usano questa verifica. Puoi comunque annullare con Ctrl+Z.`)) return;
      version.sections = version.sections.filter((item) => item.id !== section.id);
      removeSectionScores(section.id, getSelectedTest()?.id);
      saveState();
      renderConfig();
      renderTestTable();
    });

    card.querySelector(".add-subsection").addEventListener("click", () => {
      const lastSubsection = section.subsections[section.subsections.length - 1];
      section.subsections.push(createSubsection(lastSubsection));
      saveState();
      renderConfig();
      renderTestTable();
    });

    section.subsections.forEach((subsection) => {
      const subRow = subsectionTemplate.content.firstElementChild.cloneNode(true);
      const subNameInput = subRow.querySelector(".subsection-name");
      const subCategoryInput = subRow.querySelector(".subsection-category");
      const subWeightInput = subRow.querySelector(".subsection-weight");
      const subMaxInput = subRow.querySelector(".subsection-max");
      subNameInput.value = subsection.name;
      populateCategorySelect(subCategoryInput, subsection.category ?? "");
      subWeightInput.value = subsection.weight ?? "";
      subMaxInput.value = subsection.max ?? "";

      subNameInput.addEventListener("change", (event) => {
        subsection.name = event.target.value;
        saveState();
        renderTestTable();
      });

      subCategoryInput.addEventListener("change", (event) => {
        subsection.category = event.target.value;
        saveState();
        renderTestTable();
      });

      subWeightInput.addEventListener("change", (event) => {
        subsection.weight = parseNumber(event.target.value);
        saveState();
        renderConfig();
        renderTestTable();
      });

      subMaxInput.addEventListener("change", (event) => {
        subsection.max = parseNumber(event.target.value);
        saveState();
        renderConfig();
        renderTestTable();
      });

      subRow.querySelector(".remove-subsection").addEventListener("click", () => {
        if (!confirm(`Eliminare la subsection "${subsection.name || "senza nome"}"? Verranno cancellati per sempre tutti i voti già inseriti qui, per TUTTI gli alunni di TUTTE le classi che usano questa verifica. Puoi comunque annullare con Ctrl+Z.`)) return;
        section.subsections = section.subsections.filter(
          (item) => item.id !== subsection.id
        );
        removeSubsectionScores(section.id, subsection.id, getSelectedTest()?.id);
        saveState();
        renderConfig();
        renderTestTable();
      });

      subsectionsContainer.appendChild(subRow);
    });

    sectionsContainer.appendChild(card);
  });
}

function renderTestTable() {
  // Salva la posizione del focus prima di ricostruire il DOM
  const activeEl = document.activeElement;
  let focusRowIdx = -1, focusCellIdx = -1, focusCursorPos = -1, focusRawValue = null;
  if (activeEl && gradeTable.contains(activeEl) && activeEl.tagName === "INPUT") {
    const row = activeEl.closest("tr");
    const cell = activeEl.closest("td");
    if (row && cell && row.parentElement.tagName === "TBODY") {
      focusRowIdx = Array.from(row.parentElement.children).indexOf(row);
      focusCellIdx = Array.from(row.children).indexOf(cell);
      focusCursorPos = activeEl.selectionStart ?? -1;
      focusRawValue = activeEl.value; // preserva il testo grezzo es. "7." o "1,5"
    }
  }

  // La selezione (celle evidenziate) sopravvive al re-render, per posizione
  const prevSelection = getSelectionCoords();
  clearSelection();

  gradeTable.innerHTML = "";
  warningArea.innerHTML = "";

  const selectedClass = getSelectedClass();
  const selectedTest = getSelectedTest();
  const students = selectedClass?.students ?? [];

  testClassSelect.innerHTML = "";
  state.classes.forEach((classItem) => {
    const option = document.createElement("option");
    option.value = classItem.id;
    option.textContent = classItem.name || "Class";
    if (classItem.id === state.selectedClassId) {
      option.selected = true;
    }
    testClassSelect.appendChild(option);
  });

  testSelect.innerHTML = "";
  state.tests
    .filter((test) => !test.archived)
    .forEach((test) => {
      const option = document.createElement("option");
      option.value = test.id;
      option.textContent = test.title || "Verifica";
      if (test.id === state.selectedTestId) {
        option.selected = true;
      }
      testSelect.appendChild(option);
    });

  if (!selectedTest) {
    return;
  }

  ensureTestVersions(selectedTest);
  saveState(); // Salva se versioni sono state aggiunte
  ensureVersionSelections();

  testVersionSelect.innerHTML = "";
  selectedTest.versions.forEach((version) => {
    const option = document.createElement("option");
    option.value = version.id;
    option.textContent = version.name || "Versione";
    if (version.id === state.selectedTestVersionId) {
      option.selected = true;
    }
    testVersionSelect.appendChild(option);
  });

  const defaultVersion = getDefaultVersion(selectedTest);
  const activeVersion =
    getVersionById(selectedTest, state.selectedTestVersionId) ??
    defaultVersion;
  const facilitatedVersionId = getFacilitatedVersionId(selectedTest);

  // Applica la classe CSS per la versione facilitata
  gradeTable.classList.remove("facilitata-version");
  const isViewingFacilitatedVersion = state.selectedTestVersionId === facilitatedVersionId;
  if (isViewingFacilitatedVersion) {
    gradeTable.classList.add("facilitata-version");
  }

  // Mostra/nascondi il bottone "Copia struttura da Standard"
  if (facilitatedActionArea) {
    facilitatedActionArea.innerHTML = "";
    if (isViewingFacilitatedVersion && defaultVersion && activeVersion && activeVersion.id !== defaultVersion.id) {
      const copyBtn = document.createElement("button");
      copyBtn.className = "btn btn-secondary btn-copy-from-standard";
      copyBtn.textContent = "📋 Copia sezioni/pesi/max dalla versione Standard";
      copyBtn.title = "Sovrascrive la struttura (sezioni, sottosezioni, pesi e massimi) della versione Facilitata con quella della versione Standard. I voti non vengono toccati.";
      copyBtn.addEventListener("click", () => {
        if (!confirm("Copiare la struttura dalla versione Standard? Le sezioni, sottosezioni, pesi e massimi della versione Facilitata verranno sostituiti. I voti inseriti fin qui resteranno.")) return;
        activeVersion.sections = cloneSections(defaultVersion.sections);
        saveState();
        renderTestTable();
      });
      facilitatedActionArea.appendChild(copyBtn);
    }
  }

  const thead = document.createElement("thead");
  const headerRow = document.createElement("tr");
  const subHeaderRow = document.createElement("tr");
  const weightRow = document.createElement("tr");
  const maxRow = document.createElement("tr");

  const studentHeader = document.createElement("th");
  studentHeader.textContent = "Studente";
  studentHeader.classList.add("student-col");
  studentHeader.rowSpan = 4;
  headerRow.appendChild(studentHeader);

  const versionHeader = document.createElement("th");
  versionHeader.innerHTML = '<span class="vertical-label">Facilitata</span>';
  versionHeader.title = "Spunta se lo studente ha ricevuto la verifica facilitata (vale solo per questa verifica)";
  versionHeader.classList.add("dsa-col");
  versionHeader.rowSpan = 4;
  headerRow.appendChild(versionHeader);

  const sections = activeVersion?.sections ?? [];
  let columnCounter = 0;
  const sectionHeaderCells = [];

  sections.forEach((section) => {
    if (!Array.isArray(section.subsections)) {
      section.subsections = [];
    }
    if (section.subsections.length === 0) {
      section.subsections.push(
        createSubsection({ weight: section.weight, max: section.max }, `${section.name}1`)
      );
      saveState();
    }

    const isFlat = Boolean(section.flat) && section.subsections.length === 1;
    const th = document.createElement("th");
    th.colSpan = section.subsections.length;
    if (isFlat) {
      th.rowSpan = 2;
      th.classList.add("flat-header");
    }
    const headerWrap = document.createElement("div");
    headerWrap.classList.add("section-header-cell");

    const sectionNameInput = document.createElement("input");
    sectionNameInput.type = "text";
    sectionNameInput.value = section.name || "Section";
    sectionNameInput.addEventListener("change", (event) => {
      section.name = event.target.value;
      if (isFlat) section.subsections[0].name = section.name;
      saveState();
      renderTestTable();
    });
    headerWrap.appendChild(sectionNameInput);

    const sectionCategory = getSectionCategory(section);
    if (sectionCategory) {
      const catBadge = document.createElement("span");
      catBadge.classList.add("subsection-category-badge");
      catBadge.textContent = sectionCategory.charAt(0).toUpperCase();
      catBadge.title = `${sectionCategory} (vale per tutta la sezione)`;
      headerWrap.appendChild(catBadge);
    }

    const menuBtn = document.createElement("button");
    menuBtn.type = "button";
    menuBtn.classList.add("header-menu-btn");
    menuBtn.textContent = "⋮";
    menuBtn.title = "Clicca per il menu, trascina per spostare la colonna";
    sectionHeaderCells.push({ th, section });

    // Trascina il ⋮ per spostare la sezione (colonna) a sinistra/destra.
    let justDragged = false;
    menuBtn.addEventListener("mousedown", (event) => {
      if (event.button !== 0) return;
      const startX = event.clientX;
      let dragging = false;
      const onMove = (e) => {
        if (!dragging && Math.abs(e.clientX - startX) > 5) {
          dragging = true;
          th.classList.add("section-dragging");
          document.body.style.cursor = "grabbing";
        }
        if (!dragging) return;
        sectionHeaderCells.forEach((c) => c.th.classList.remove("drop-before", "drop-after"));
        const target = findSectionDropTarget(sectionHeaderCells, e.clientX);
        if (target && target.cell.section.id !== section.id) {
          target.cell.th.classList.add(target.after ? "drop-after" : "drop-before");
        }
      };
      const onUp = (e) => {
        document.removeEventListener("mousemove", onMove);
        document.removeEventListener("mouseup", onUp);
        document.body.style.cursor = "";
        th.classList.remove("section-dragging");
        sectionHeaderCells.forEach((c) => c.th.classList.remove("drop-before", "drop-after"));
        if (!dragging) return;
        justDragged = true;
        setTimeout(() => (justDragged = false), 0);
        const target = findSectionDropTarget(sectionHeaderCells, e.clientX);
        if (!target || target.cell.section.id === section.id) return;
        const list = activeVersion.sections;
        const from = list.findIndex((s) => s.id === section.id);
        if (from < 0) return;
        const [moved] = list.splice(from, 1);
        let to = list.findIndex((s) => s.id === target.cell.section.id);
        if (target.after) to += 1;
        list.splice(to, 0, moved);
        saveState();
        renderTestTable();
      };
      document.addEventListener("mousemove", onMove);
      document.addEventListener("mouseup", onUp);
    });

    menuBtn.addEventListener("click", (event) => {
      event.stopPropagation();
      if (justDragged) return;
      const canFlat = section.subsections.length === 1;
      openHeaderMenu(menuBtn, [
        isFlat
          ? {
              label: "Dividi in sottointestazioni",
              icon: "☰",
              action: () => {
                section.flat = false;
                saveState();
                renderTestTable();
              },
            }
          : {
              label: "Solo intestazione (senza sottointestazioni)",
              icon: "▭",
              disabled: !canFlat,
              hint: canFlat ? "" : "Elimina prima le altre sottosezioni",
              action: () => {
                section.flat = true;
                section.subsections[0].name = section.name;
                saveState();
                renderTestTable();
              },
            },
        isFlat
          ? null
          : {
              label: "Aggiungi sottosezione",
              icon: "＋",
              action: () => {
                const nextSubName = `${section.name}${section.subsections.length + 1}`;
                const lastSubsection = section.subsections[section.subsections.length - 1];
                section.subsections.push(createSubsection(lastSubsection, nextSubName));
                saveState();
                renderTestTable();
              },
            },
        {
          label: "Competenza e commento…",
          icon: "🏷",
          action: () => openSectionCommentDialog(th),
        },
        {
          label: "Elimina sezione",
          icon: "×",
          danger: true,
          action: () => {
            if (confirm(`Sei sicuro di voler eliminare la section "${section.name}"? Tutti i voti andranno persi.`)) {
              activeVersion.sections = activeVersion.sections.filter((item) => item.id !== section.id);
              removeSectionScores(section.id, selectedTest?.id);
              saveState();
              renderTestTable();
            }
          },
        },
      ]);
    });
    headerWrap.appendChild(menuBtn);

    th.appendChild(headerWrap);
    attachHeaderCommentTrigger(th, section, "comment", true);
    if (isFlat) {
      th.classList.add("column-selectable");
      const flatColIdx = columnCounter;
      th.addEventListener("mousedown", (event) => {
        if (event.button !== 0) return;
        if (event.target.closest("input, button, .comment-trigger")) return;
        event.preventDefault();
        prepareHeaderSelection();
        selectEntireColumn(flatColIdx + 2);
      });
    }
    headerRow.appendChild(th);

    section.subsections.forEach((subsection, subsectionIndex) => {
      const colIdxInSubHeader = columnCounter++;
      const subTh = document.createElement("th");
      subTh.classList.add("subheader");
      const isLastSubsection = subsectionIndex === section.subsections.length - 1;
      if (isLastSubsection) {
        subTh.classList.add("section-divider");
      }
      const subHeaderWrap = document.createElement("div");
      subHeaderWrap.classList.add("subheader-cell");
      const subNameInput = document.createElement("input");
      subNameInput.type = "text";
      subNameInput.value = subsection.name || "Subsection";
      subNameInput.addEventListener("change", (event) => {
        subsection.name = event.target.value;
        saveState();
        renderTestTable();
      });
      subHeaderWrap.appendChild(subNameInput);

      if (subsection.category) {
        const catBadge = document.createElement("span");
        catBadge.classList.add("subsection-category-badge");
        catBadge.textContent = subsection.category.charAt(0).toUpperCase();
        catBadge.title = subsection.category;
        subHeaderWrap.appendChild(catBadge);
      }

      const removeBtn = document.createElement("button");
      removeBtn.type = "button";
      removeBtn.classList.add("subsection-remove");
      removeBtn.textContent = "×";
      removeBtn.title = "Elimina questa subsection e tutti i voti associati";
      removeBtn.addEventListener("click", () => {
        if (!confirm(`Sei sicuro di voler eliminare la subsection "${subsection.name || "senza nome"}"? Tutti i voti già inseriti qui andranno persi per TUTTI gli alunni di TUTTE le classi che usano questa verifica. Puoi comunque annullare con Ctrl+Z.`)) return;
        section.subsections = section.subsections.filter(
          (item) => item.id !== subsection.id
        );
        removeSubsectionScores(section.id, subsection.id, getSelectedTest()?.id);
        saveState();
        renderTestTable();
      });
      subHeaderWrap.appendChild(removeBtn);

      subTh.appendChild(subHeaderWrap);
      attachHeaderCommentTrigger(subTh, subsection, "comment", true);

      // Click sull'intestazione (fuori da input/bottoni) → seleziona TUTTA la
      // colonna di voti di questa subsection, come cliccare la lettera di
      // colonna in Excel. Da lì: Ctrl+C, clic sulla colonna di destinazione,
      // Ctrl+V (il copia/incolla esistente funziona già su qualsiasi colonna).
      subTh.classList.add("column-selectable");
      subTh.title = "Clicca per selezionare tutta la colonna";
      // mousedown (non click): se si stava scrivendo in una cella, il blur
      // ridisegna la tabella e il click andrebbe perso.
      subTh.addEventListener("mousedown", (event) => {
        if (event.button !== 0) return;
        if (event.target.closest("input, button, .comment-trigger")) return;
        event.preventDefault();
        prepareHeaderSelection();
        // +2: le colonne "Studente" e "Facilitata" hanno rowSpan e non hanno
        // una cella propria in subHeaderRow, ma ce l'hanno in ogni riga del tbody.
        selectEntireColumn(colIdxInSubHeader + 2);
      });

      if (!isFlat) subHeaderRow.appendChild(subTh);

      const weightTh = document.createElement("th");
      weightTh.classList.add("subheader", "weight-th");
      if (isLastSubsection) {
        weightTh.classList.add("section-divider");
      }
      const weightInput = document.createElement("input");
      weightInput.type = "number";
      weightInput.step = "1";
      weightInput.min = "0";
      weightInput.value = getSubsectionWeight(subsection);
      weightInput.addEventListener("change", (event) => {
        subsection.weight = parseNumber(event.target.value);
        saveState();
        renderTestTable();
      });
      weightTh.appendChild(weightInput);
      attachHeaderCommentTrigger(weightTh, subsection, "weightComment");
      weightRow.appendChild(weightTh);

      const maxTh = document.createElement("th");
      maxTh.classList.add("subheader");
      if (isLastSubsection) {
        maxTh.classList.add("section-divider");
      }
      const maxInput = document.createElement("input");
      maxInput.type = "number";
      maxInput.step = "any";
      maxInput.min = "0";
      maxInput.value = getSubsectionMax(
        section,
        subsection,
        getSectionTotals(section).fallbackPerSubMax
      );
      maxInput.addEventListener("change", (event) => {
        subsection.max = parseNumber(event.target.value);
        saveState();
        renderTestTable();
      });
      maxTh.appendChild(maxInput);
      attachHeaderCommentTrigger(maxTh, subsection, "maxComment");
      maxRow.appendChild(maxTh);
    });
  });

  // Dedicated "+ Section" column between last section and FINAL
  const addSectionColTh = document.createElement("th");
  addSectionColTh.classList.add("add-section-col-th");
  addSectionColTh.rowSpan = 3;
  const addSectionBarBtn = document.createElement("button");
  addSectionBarBtn.type = "button";
  addSectionBarBtn.classList.add("btn-add-section-bar");
  addSectionBarBtn.textContent = "+ Section";
  addSectionBarBtn.addEventListener("click", () => {
    if (!activeVersion) return;
    const nextLetter = String.fromCharCode(65 + activeVersion.sections.length);
    activeVersion.sections.push(createSection(nextLetter));
    saveState();
    renderTestTable();
  });
  addSectionColTh.appendChild(addSectionBarBtn);
  headerRow.appendChild(addSectionColTh);

  const finalHeader = document.createElement("th");
  finalHeader.classList.add("final-col");
  const finalHeaderWrap = document.createElement("div");
  finalHeaderWrap.classList.add("section-header-cell");
  const finalLabel = document.createElement("span");
  finalLabel.textContent = "FINAL";
  finalHeaderWrap.appendChild(finalLabel);
  finalHeader.appendChild(finalHeaderWrap);
  finalHeader.rowSpan = 3;
  headerRow.appendChild(finalHeader);

  // Riga 4 (maxRow): aggiunge label per la colonna spunta e placeholder per FINAL
  if (!selectedTest.checkboxLabel) selectedTest.checkboxLabel = "";
  const checkLabelTh = document.createElement("th");
  checkLabelTh.classList.add("subheader", "check-label-th");
  const checkLabelInput = document.createElement("input");
  checkLabelInput.type = "text";
  checkLabelInput.value = selectedTest.checkboxLabel;
  checkLabelInput.placeholder = "⌛";
  checkLabelInput.addEventListener("input", (e) => {
    const newLabel = e.target.value.trim();
    gradeTable.querySelectorAll(".check-cell-wrapper input[type='checkbox']").forEach(cb => {
      cb.title = newLabel;
    });
    gradeTable.querySelectorAll(".check-note-input[data-uses-label]").forEach(div => {
      div.textContent = newLabel;
    });
  });
  checkLabelInput.addEventListener("change", (e) => {
    selectedTest.checkboxLabel = e.target.value.trim();
    saveState();
    renderTestTable();
  });
  // Clessidra = testo libero (etichetta della spunta).
  // Triangolino a destra = condizione: +1, +½, −1, −½… Se non scegli nulla,
  // mettere la spunta non cambia il voto.
  const bonusNow = getCheckBonus(selectedTest);
  const checkLabelWrap = document.createElement("div");
  checkLabelWrap.className = "check-label-wrap";
  checkLabelWrap.appendChild(checkLabelInput);
  if (bonusNow !== 0) {
    const checkBonusBadge = document.createElement("span");
    checkBonusBadge.className = "check-bonus-badge" + (bonusNow < 0 ? " is-malus" : "");
    checkBonusBadge.textContent = formatCheckBonus(bonusNow);
    checkLabelWrap.appendChild(checkBonusBadge);
  }

  const checkBonusTrigger = document.createElement("div");
  checkBonusTrigger.className = "check-bonus-trigger" + (bonusNow > 0 ? " has-bonus" : "") + (bonusNow < 0 ? " has-malus" : "");
  checkBonusTrigger.title = bonusNow !== 0
    ? `Con la spunta il voto cambia di ${formatCheckBonus(bonusNow)} (clicca per cambiare)`
    : "Clicca per impostare cosa fa la spunta al voto (+1, +½, −1, −½…)";
  checkBonusTrigger.addEventListener("click", (e) => {
    e.stopPropagation();
    if (openCheckBonusMenu._el && openCheckBonusMenu._anchor === checkBonusTrigger) {
      closeCheckBonusMenu();
    } else {
      openCheckBonusMenu(checkBonusTrigger, selectedTest);
    }
  });

  checkLabelTh.appendChild(checkLabelWrap);
  checkLabelTh.appendChild(checkBonusTrigger);
  maxRow.appendChild(checkLabelTh);

  const finalMaxTh = document.createElement("th");
  finalMaxTh.classList.add("subheader", "final-col");
  maxRow.appendChild(finalMaxTh);

  thead.appendChild(headerRow);
  thead.appendChild(subHeaderRow);
  thead.appendChild(weightRow);
  thead.appendChild(maxRow);
  gradeTable.appendChild(thead);

  const tbody = document.createElement("tbody");
  const warnings = [];
  const facilitatedVersionObj = getVersionById(selectedTest, facilitatedVersionId);

  students.forEach((student) => {
    const row = document.createElement("tr");

    // Per-verifica: lo studente ha ricevuto la versione facilitata di QUESTA verifica
    const isFacilitated = isStudentFacilitated(student, selectedTest);

    // Se facilitato, forza automaticamente la versione facilitata per questa verifica
    const effectiveVersionId = isFacilitated && facilitatedVersionId
      ? facilitatedVersionId
      : getStudentVersionId(student, selectedTest.id, defaultVersion?.id);

    const isActiveVersion = effectiveVersionId === activeVersion?.id;

    if (isFacilitated) {
      row.classList.add("facilitated-row");
    }
    if (!isActiveVersion) {
      row.classList.add("version-mismatch");
    }

    const studentCell = document.createElement("td");
    studentCell.classList.add("student-cell");

    // Maniglia "numero di riga" come in Excel: clic → seleziona tutti i voti
    // della riga (poi Ctrl+C / Ctrl+X / Ctrl+V / Canc).
    const rowHandle = document.createElement("span");
    rowHandle.className = "row-select-handle";
    rowHandle.textContent = String(tbody.children.length + 1);
    rowHandle.title = "Clicca per selezionare tutta la riga";
    rowHandle.addEventListener("mousedown", (event) => {
      if (event.button !== 0) return;
      event.preventDefault();
      event.stopPropagation();
      const rowIdx = Array.from(tbody.children).indexOf(row);
      prepareHeaderSelection();
      selectEntireRow(rowIdx);
    });
    rowHandle.addEventListener("click", (event) => event.stopPropagation());
    studentCell.appendChild(rowHandle);

    const studentInput = document.createElement("input");
    studentInput.type = "text";
    studentInput.value = student.name || "";
    studentInput.addEventListener("change", (event) => {
      student.name = event.target.value;
      saveState();
    });
    studentCell.appendChild(studentInput);
    // asterisco con i codici PDP (solo per l'insegnante, vedi pdp.js)
    const pdpMark = typeof pdpStar === "function" ? pdpStar(student) : null;
    if (pdpMark) studentCell.appendChild(pdpMark);
    
    // Aggiungi click handler per cambiare versione
    studentCell.style.cursor = "pointer";
    studentCell.addEventListener("click", (event) => {
      if (event.target !== studentInput) {
        if (isFacilitated) {
          state.selectedTestVersionId = facilitatedVersionId;
        } else {
          state.selectedTestVersionId = activeVersion?.id;
        }
        saveState();
        renderTestTable();
      }
    });
    
    row.appendChild(studentCell);

    const versionCell = document.createElement("td");
    versionCell.classList.add("dsa-cell");
    versionCell.style.textAlign = "center";
    const versionToggle = document.createElement("input");
    versionToggle.type = "checkbox";
    versionToggle.checked = isFacilitated;
    versionToggle.title = "Ha ricevuto la verifica facilitata (vale solo per questa verifica)";
    versionToggle.addEventListener("change", (event) => {
      // Vale solo per la verifica corrente
      setStudentFacilitated(student, selectedTest, event.target.checked);
      saveState();
      renderTestTable();
    });
    versionCell.appendChild(versionToggle);
    
    // Aggiungi click handler per cambiare versione (ignora click sulla checkbox)
    versionCell.style.cursor = "pointer";
    versionCell.addEventListener("click", (event) => {
      // Ignora click diretti sulla checkbox stessa
      if (event.target === versionToggle) {
        return;
      }
      if (isFacilitated) {
        state.selectedTestVersionId = facilitatedVersionId;
      } else {
        state.selectedTestVersionId = activeVersion?.id;
      }
      saveState();
      renderTestTable();
    });
    
    row.appendChild(versionCell);

    sections.forEach((section, sectionIndex) => {
      const sectionScore = getSectionScore(student, selectedTest, section);
      const hasSubsections = section.subsections.length > 0;

      if (hasSubsections) {
        section.subsections.forEach((subsection, subsectionIndex) => {
          const cell = document.createElement("td");
          const isLastSubsection = subsectionIndex === section.subsections.length - 1;
          if (isLastSubsection) {
            cell.classList.add("section-divider");
          }
          // Logica di disabilitazione: Standard disabilita chi ha spunta, Facilitata disabilita chi NON l'ha
          const shouldDisable = (state.selectedTestVersionId === facilitatedVersionId) ? 
            (!isFacilitated) : 
            (isFacilitated);
          const input = createScoreInput(
            student,
            selectedTest.id,
            section.id,
            subsection.id,
            "subsection",
            shouldDisable,
            getSubsectionMax(section, subsection, getSectionTotals(section).fallbackPerSubMax)
          );
          cell.appendChild(input);
          attachCommentTrigger(cell, student, selectedTest.id, section.id, subsection.id);
          
          // Aggiungi click handler per cambiare versione
          cell.style.cursor = "pointer";
          cell.addEventListener("click", (event) => {
            if (event.target !== input && !event.target.classList.contains("comment-trigger")) {
              if (isFacilitated) {
                state.selectedTestVersionId = facilitatedVersionId;
              } else {
                state.selectedTestVersionId = activeVersion?.id;
              }
              saveState();
              renderTestTable();
            }
          });
          
          row.appendChild(cell);
        });
      } else {
        const cell = document.createElement("td");
        // Logica di disabilitazione: Standard disabilita chi ha spunta, Facilitata disabilita chi NON l'ha
        const shouldDisable = (state.selectedTestVersionId === facilitatedVersionId) ? 
          (!isFacilitated) : 
          (isFacilitated);
        const input = createScoreInput(
          student,
          selectedTest.id,
          section.id,
          null,
          "section",
          shouldDisable,
          getSectionMax(section)
        );
        cell.appendChild(input);
        attachCommentTrigger(cell, student, selectedTest.id, section.id, null);
        
        // Aggiungi click handler per cambiare versione
        cell.style.cursor = "pointer";
        cell.addEventListener("click", (event) => {
          if (event.target !== input && !event.target.classList.contains("comment-trigger")) {
            if (isFacilitated) {
              state.selectedTestVersionId = facilitatedVersionId;
            } else {
              state.selectedTestVersionId = activeVersion?.id;
            }
            saveState();
            renderTestTable();
          }
        });
        
        row.appendChild(cell);
      }

      if (getSectionMax(section) != null && sectionScore > getSectionMax(section)) {
        warnings.push(
          `${student.name || "Student"}: ${section.name || "Section"} exceeds max (${sectionScore} > ${getSectionMax(section)})`
        );
      }
    });

    // Colonna spunta: checkbox per criteri binari (es. consegnato in tempo, ordinato…)
    const addSectionPlaceholderTd = document.createElement("td");
    addSectionPlaceholderTd.classList.add("add-section-col-td");

    if (!student.checks) student.checks = {};
    if (!student.checks[selectedTest.id]) {
      student.checks[selectedTest.id] = { checked: false, note: "" };
    }
    const checkData = student.checks[selectedTest.id];

    const checkWrapper = document.createElement("div");
    checkWrapper.classList.add("check-cell-wrapper");

    const checkboxEl = document.createElement("input");
    checkboxEl.type = "checkbox";
    checkboxEl.checked = Boolean(checkData.checked);
    checkboxEl.title = selectedTest.checkboxLabel || "";
    checkboxEl.addEventListener("change", (e) => {
      checkData.checked = e.target.checked;
      saveState();
      // Con un bonus/malus attivo (generale o del singolo studente) il voto cambia
      if (getStudentCheckBonusSetting(student, selectedTest) !== 0) render();
    });
    checkWrapper.appendChild(checkboxEl);

    // Bonus/malus di QUESTO studente (piccola etichetta accanto alla spunta)
    const studentBonus = getStudentCheckBonusSetting(student, selectedTest);
    const hasOwnBonus = hasStudentOwnCheckBonus(student, selectedTest);
    if (checkData.checked && studentBonus !== 0) {
      const badge = document.createElement("span");
      badge.className = "check-student-badge" + (studentBonus < 0 ? " is-malus" : "");
      badge.textContent = formatCheckBonus(studentBonus);
      checkWrapper.appendChild(badge);
    }

    // Nuvoletta al passaggio del mouse: il commento dello studente,
    // oppure (se non c'è) l'etichetta della colonna
    const noteEl = document.createElement("div");
    noteEl.classList.add("check-note-input");
    if (checkData.note) {
      noteEl.textContent = checkData.note;
    } else {
      noteEl.textContent = selectedTest.checkboxLabel || "";
      noteEl.dataset.usesLabel = "1";
    }
    checkWrapper.appendChild(noteEl);

    addSectionPlaceholderTd.appendChild(checkWrapper);

    // Triangolino della cella: scelta per questo studente + commento
    const studentCheckTrigger = document.createElement("div");
    studentCheckTrigger.className =
      "check-student-trigger" +
      (hasOwnBonus || checkData.note ? " is-custom" : "");
    studentCheckTrigger.title = checkData.note
      ? `${formatCheckBonus(studentBonus) || "Nessun cambio"} — ${checkData.note}`
      : "Clicca per scegliere cosa fa la spunta a questo studente e scrivere un commento";
    studentCheckTrigger.addEventListener("click", (e) => {
      e.stopPropagation();
      if (openCheckBonusMenu._el && openCheckBonusMenu._anchor === studentCheckTrigger) {
        closeCheckBonusMenu();
      } else {
        openCheckBonusMenu(studentCheckTrigger, selectedTest, student);
      }
    });
    addSectionPlaceholderTd.appendChild(studentCheckTrigger);
    row.appendChild(addSectionPlaceholderTd);

    const finalCell = document.createElement("td");
    finalCell.classList.add("final-cell");

    // Cross-version: DSA student on standard page → grey facilitated score;
    //                non-DSA student on facilitated page → grey standard score
    let scoreToShow, isCrossVersion, versionForScore;
    if (isViewingFacilitatedVersion) {
      if (isFacilitated) {
        versionForScore = activeVersion;
        scoreToShow = getFinalScore(student, selectedTest, versionForScore);
        isCrossVersion = false;
      } else {
        versionForScore = defaultVersion;
        scoreToShow = getFinalScore(student, selectedTest, versionForScore);
        isCrossVersion = true;
      }
    } else {
      if (isFacilitated) {
        versionForScore = facilitatedVersionObj;
        scoreToShow = getFinalScore(student, selectedTest, versionForScore);
        isCrossVersion = true;
      } else {
        versionForScore = activeVersion;
        scoreToShow = getFinalScore(student, selectedTest, versionForScore);
        isCrossVersion = false;
      }
    }

    const notGradedYet = !isCrossVersion && !hasAnyScoreEntered(student, selectedTest, versionForScore);

    if (notGradedYet) {
      // Nessun voto inserito: non è "0 insufficiente", è semplicemente da fare.
      finalCell.textContent = "—";
      finalCell.classList.add("not-graded");
      finalCell.title = "Nessun voto inserito ancora";
    } else {
      finalCell.textContent = formatScore(scoreToShow);
      if (isCrossVersion) {
        finalCell.classList.add("cross-version-score");
      } else {
        if (isLowGrade(scoreToShow)) finalCell.classList.add("low-grade");
        const tierClass = gradeTierClass(scoreToShow);
        if (tierClass) finalCell.classList.add(tierClass);
        markFinalCellBonus(finalCell, student, selectedTest);
      }
    }
    row.appendChild(finalCell);

    tbody.appendChild(row);
  });

  gradeTable.appendChild(tbody);

  restoreSelectionCoords(prevSelection);

  // Ripristina il focus sulla stessa cella dopo il re-render
  if (focusRowIdx >= 0 && focusCellIdx >= 0) {
    const tbody2 = gradeTable.querySelector("tbody");
    if (tbody2) {
      const targetRow = tbody2.children[focusRowIdx];
      if (targetRow) {
        const targetCell = targetRow.children[focusCellIdx];
        if (targetCell) {
          const targetInput = targetCell.querySelector("input");
          if (targetInput && !targetInput.disabled) {
            // Ripristina il testo grezzo prima del focus, così '7.' non viene troncato
            if (focusRawValue !== null) {
              targetInput.value = focusRawValue;
            }
            targetInput.focus();
            if (focusCursorPos >= 0) {
              try { targetInput.setSelectionRange(focusCursorPos, focusCursorPos); } catch (e) {}
            }
          }
        }
      }
    }
  }

  warnings.forEach((message) => {
    const warning = document.createElement("div");
    warning.classList.add("warning");
    warning.textContent = message;
    warningArea.appendChild(warning);
  });
}

function createScoreInput(
  student,
  testId,
  sectionId,
  subsectionId,
  type,
  isDisabled = false,
  maxValue = null
) {
  ensureScoreStore(student, testId, sectionId);
  const input = document.createElement("input");
  input.type = "number";
  input.classList.add("score-input"); // solo queste celle si copiano/incollano
  input.step = "any";
  input.min = "0";
  input.disabled = Boolean(isDisabled);

  if (type === "subsection") {
    const value = student.scores[testId][sectionId].subsections[subsectionId];
    input.value = value ?? "";
  } else {
    input.value = student.scores[testId][sectionId].direct ?? "";
  }

  // Al click su una cella vuota compare in grigio chiaro il voto massimo
  // della colonna; il doppio click lo inserisce.
  if (maxValue != null && !input.disabled) {
    const maxText = String(formatScore(maxValue));
    input.addEventListener("focus", () => {
      if (input.value === "") input.placeholder = maxText;
    });
    input.addEventListener("blur", () => {
      input.placeholder = "";
    });
    input.addEventListener("dblclick", () => {
      if (input.value !== "") return;
      input.value = maxText;
      input.dispatchEvent(new Event("input", { bubbles: true }));
      input.select();
    });
  }

  input.addEventListener("blur", (event) => {
    const value = parseNumber(event.target.value);
    if (type === "subsection") {
      student.scores[testId][sectionId].subsections[subsectionId] = value;
    } else {
      student.scores[testId][sectionId].direct = value;
    }
    saveState();
    // Re-render completo solo quando si lascia la cella, mai durante la digitazione
    if (!isNavigatingWithArrows) {
      renderTestTable();
    }
  });

  // Aggiorna solo lo stato mentre si digita (nessun re-render DOM)
  input.addEventListener("input", (event) => {
    const value = parseNumber(event.target.value);
    if (type === "subsection") {
      student.scores[testId][sectionId].subsections[subsectionId] = value;
    } else {
      student.scores[testId][sectionId].direct = value;
    }
    // Aggiorna la cella FINAL della riga in-place, senza toccare il DOM dell'input attivo
    updateFinalCellInRow(input, student, getSelectedTest());
    // Il colore del triangolino dipende anche dal voto (giudizio della griglia)
    input.parentElement?.querySelector(".comment-trigger")?._commentRefresh?.();
  });

  // Navigazione tra celle con frecce della tastiera
  input.addEventListener("keydown", (event) => {
    if (event.key === "ArrowRight") {
      event.preventDefault();
      // Salva il valore PRIMA di navigare
      const value = parseNumber(input.value);
      if (type === "subsection") {
        student.scores[testId][sectionId].subsections[subsectionId] = value;
      } else {
        student.scores[testId][sectionId].direct = value;
      }
      saveState();
      
      isNavigatingWithArrows = true;
      const cell = input.parentElement;
      const nextCell = cell.nextElementSibling;
      if (nextCell) {
        const nextInput = nextCell.querySelector("input");
        if (nextInput && !nextInput.disabled) {
          nextInput.focus();
          nextInput.select();
        }
      }
      isNavigatingWithArrows = false;
    } else if (event.key === "ArrowLeft") {
      event.preventDefault();
      // Salva il valore PRIMA di navigare
      const value = parseNumber(input.value);
      if (type === "subsection") {
        student.scores[testId][sectionId].subsections[subsectionId] = value;
      } else {
        student.scores[testId][sectionId].direct = value;
      }
      saveState();
      
      isNavigatingWithArrows = true;
      const cell = input.parentElement;
      const prevCell = cell.previousElementSibling;
      if (prevCell) {
        const prevInput = prevCell.querySelector("input");
        if (prevInput && !prevInput.disabled) {
          prevInput.focus();
          prevInput.select();
        }
      }
      isNavigatingWithArrows = false;
    } else if (event.key === "ArrowDown") {
      event.preventDefault();
      // Salva il valore PRIMA di navigare
      const value = parseNumber(input.value);
      if (type === "subsection") {
        student.scores[testId][sectionId].subsections[subsectionId] = value;
      } else {
        student.scores[testId][sectionId].direct = value;
      }
      saveState();
      
      isNavigatingWithArrows = true;
      const cell = input.parentElement;
      const row = cell.parentElement;
      const cellIndex = Array.from(row.children).indexOf(cell);
      const nextRow = row.nextElementSibling;
      if (nextRow) {
        const nextCell = nextRow.children[cellIndex];
        if (nextCell) {
          const nextInput = nextCell.querySelector("input");
          if (nextInput && !nextInput.disabled) {
            nextInput.focus();
            nextInput.select();
          }
        }
      }
      isNavigatingWithArrows = false;
    } else if (event.key === "ArrowUp") {
      event.preventDefault();
      // Salva il valore PRIMA di navigare
      const value = parseNumber(input.value);
      if (type === "subsection") {
        student.scores[testId][sectionId].subsections[subsectionId] = value;
      } else {
        student.scores[testId][sectionId].direct = value;
      }
      saveState();
      
      isNavigatingWithArrows = true;
      const cell = input.parentElement;
      const row = cell.parentElement;
      const cellIndex = Array.from(row.children).indexOf(cell);
      const prevRow = row.previousElementSibling;
      if (prevRow) {
        const prevCell = prevRow.children[cellIndex];
        if (prevCell) {
          const prevInput = prevCell.querySelector("input");
          if (prevInput && !prevInput.disabled) {
            prevInput.focus();
            prevInput.select();
          }
        }
      }
      isNavigatingWithArrows = false;
    }
  });

  // Inizializza la multi-selezione per questo input
  initializeInputSelection(input);

  return input;
}

/**
 * Aggiorna solo la cella FINAL della riga senza ricostruire tutto il DOM.
 * Chiamata durante la digitazione per mostrare il voto finale in tempo reale.
 */
/**
 * Categoria (competenza) comune a tutte le sottosezioni di una sezione.
 * Se le sottosezioni hanno categorie diverse, torna "" (nessuna comune).
 */
function getSectionCategory(section) {
  const subs = section?.subsections ?? [];
  if (subs.length === 0) return section?.category || "";
  const first = subs[0].category || "";
  return subs.every((sub) => (sub.category || "") === first) ? first : "";
}

/** Apre la finestra commento/competenza di una sezione (la stessa del triangolino). */
function openSectionCommentDialog(th) {
  const trigger = th.querySelector(":scope > .comment-trigger");
  if (trigger) trigger.click();
}

/**
 * Piccolo menu a comparsa ancorato a un bottone. Ogni voce:
 * { label, icon, action, danger?, disabled?, hint? }. null = ignorata.
 */
function openHeaderMenu(anchor, items) {
  document.querySelectorAll(".header-menu").forEach((el) => el.remove());
  const menu = document.createElement("div");
  menu.className = "header-menu";
  items.filter(Boolean).forEach((item) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "header-menu-item" + (item.danger ? " is-danger" : "");
    btn.disabled = Boolean(item.disabled);
    btn.innerHTML = '<span class="header-menu-icon"></span><span class="header-menu-label"></span>';
    btn.querySelector(".header-menu-icon").textContent = item.icon || "";
    btn.querySelector(".header-menu-label").textContent = item.label;
    if (item.hint) btn.title = item.hint;
    btn.addEventListener("click", () => {
      close();
      item.action();
    });
    menu.appendChild(btn);
  });
  document.body.appendChild(menu);
  const r = anchor.getBoundingClientRect();
  const left = Math.min(r.right - menu.offsetWidth, window.innerWidth - menu.offsetWidth - 8);
  menu.style.left = `${Math.max(8, left)}px`;
  menu.style.top = `${r.bottom + 4}px`;
  function close(e) {
    if (e && e.type === "keydown" && e.key !== "Escape") return;
    if (e && e.type === "mousedown" && menu.contains(e.target)) return;
    menu.remove();
    document.removeEventListener("mousedown", close, true);
    document.removeEventListener("keydown", close, true);
  }
  document.addEventListener("mousedown", close, true);
  document.addEventListener("keydown", close, true);
}

/**
 * Aggiunge il trigger (bordo destro cliccabile) per il commento di una cella di intestazione
 * (section, subsection, peso, punteggio massimo). Salva il commento su obj[key].
 */
function attachHeaderCommentTrigger(cell, obj, key, isSubsectionCategory = false) {
  const existingComment = obj[key];

  const trigger = document.createElement("div");
  trigger.className = "comment-trigger";
  if (existingComment) {
    trigger.classList.add("has-comment");
    trigger.title = existingComment;
    // mark the TH so CSS can color the whole header cell
    try { cell.classList.add("has-header-comment"); } catch (e) {}
  } else {
    trigger.title = "Aggiungi commento";
  }

  trigger.addEventListener("click", (e) => {
    e.stopPropagation();
    commentModalContext = { type: "header", obj, key, trigger, isSubsectionCategory };
    document.getElementById("commentTextarea").value = obj[key] || "";
    const categoryField = document.getElementById("commentCategoryField");
    const categorySelect = document.getElementById("commentCategorySelect");
    if (isSubsectionCategory) {
      categoryField.style.display = "";
      populateCategorySelect(
        categorySelect,
        Array.isArray(obj.subsections) ? getSectionCategory(obj) : obj.category || ""
      );
    } else {
      categoryField.style.display = "none";
    }
    document.getElementById("commentDialog").showModal();
    document.getElementById("commentTextarea").focus();
  });

  cell.appendChild(trigger);
}

/**
 * Aggiunge il trigger (bordo destro cliccabile) per il commento di una cella.
 */
function attachCommentTrigger(cell, student, testId, sectionId, subsectionId) {
  const trigger = document.createElement("div");
  trigger.className = "comment-trigger";
  trigger._commentRefresh = () =>
    refreshCommentTrigger(trigger, student, testId, sectionId, subsectionId);
  trigger._commentRefresh();

  trigger.addEventListener("click", (e) => {
    e.stopPropagation();
    openCommentModal(student, testId, sectionId, subsectionId, trigger);
  });

  cell.appendChild(trigger);
}

/**
 * Giudizio scritto nella Griglia di valutazione per il voto attuale della cella
 * (solo sottosezioni). Torna "" se non c'è voto o non c'è giudizio per quel voto.
 */
function getRubricJudgmentForCell(student, testId, sectionId, subsectionId) {
  if (!subsectionId) return "";
  const score = parseNumber(student.scores?.[testId]?.[sectionId]?.subsections?.[subsectionId]);
  if (score === null || score === undefined) return "";
  const test = state.tests.find((t) => t.id === testId);
  for (const version of test?.versions ?? []) {
    const section = version.sections?.find((s) => s.id === sectionId);
    const sub = section?.subsections?.find((s) => s.id === subsectionId);
    if (sub) return String(sub.rubric?.[score] ?? "").trim();
  }
  return "";
}

/**
 * Colora il triangolino della cella solo se il commento è "vero": cioè non
 * vuoto e diverso dal giudizio della Griglia per il voto inserito.
 */
function refreshCommentTrigger(trigger, student, testId, sectionId, subsectionId) {
  const key = subsectionId ?? "direct";
  const comment = String(student.scores?.[testId]?.[sectionId]?.comments?.[key] ?? "").trim();
  const judgment = getRubricJudgmentForCell(student, testId, sectionId, subsectionId);
  trigger.classList.toggle("has-comment", Boolean(comment) && comment !== judgment);
  trigger.title = comment || "Aggiungi commento";
}

/**
 * Apre la modale per inserire/modificare il commento di una cella.
 */
function openCommentModal(student, testId, sectionId, subsectionId, trigger) {
  commentModalContext = { student, testId, sectionId, subsectionId, trigger };
  const key = subsectionId ?? "direct";
  const existing = student.scores?.[testId]?.[sectionId]?.comments?.[key] ?? "";
  document.getElementById("commentTextarea").value = existing;
  document.getElementById("commentDialog").showModal();
  document.getElementById("commentTextarea").focus();
}

function updateFinalCellInRow(input, student, test) {
  const cell = input.closest("td");
  if (!cell) return;
  const row = cell.closest("tr");
  if (!row) return;
  const finalCell = row.querySelector("td.final-cell");
  if (!finalCell) return;

  const selectedTest = test ?? getSelectedTest();
  if (!selectedTest) return;

  ensureVersionSelections();
  const activeVersion = getVersionById(selectedTest, state.selectedTestVersionId)
    ?? getDefaultVersion(selectedTest);
  const finalScore = getFinalScore(student, selectedTest, activeVersion);

  finalCell.classList.remove("grade-tier-bad", "grade-tier-ok", "grade-tier-good", "not-graded");

  if (!hasAnyScoreEntered(student, selectedTest, activeVersion)) {
    finalCell.textContent = "—";
    finalCell.classList.remove("low-grade", "has-check-bonus", "has-check-malus");
    finalCell.classList.add("not-graded");
    finalCell.title = "Nessun voto inserito ancora";
    return;
  }

  finalCell.title = "";
  finalCell.textContent = formatScore(finalScore);
  finalCell.classList.toggle("low-grade", isLowGrade(finalScore));
  const tierClass = gradeTierClass(finalScore);
  if (tierClass) finalCell.classList.add(tierClass);
  markFinalCellBonus(finalCell, student, selectedTest);
}

function ensureScoreStore(student, testId, sectionId) {
  if (!student.scores[testId]) {
    student.scores[testId] = {};
  }
  if (!student.scores[testId][sectionId]) {
    student.scores[testId][sectionId] = { subsections: {}, direct: null };
  }
  if (!student.scores[testId][sectionId].subsections) {
    student.scores[testId][sectionId].subsections = {};
  }
}

function getSectionScore(student, test, section) {
  ensureScoreStore(student, test.id, section.id);
  if (!Array.isArray(section.subsections)) section.subsections = [];
  if (section.subsections.length > 0) {
    const totals = getSectionTotals(section);
    if (totals.totalWeight <= 0 || totals.totalMax <= 0) {
      return 0;
    }
    const weightedRatioSum = section.subsections.reduce((sum, subsection) => {
      const value = parseNumber(
        student.scores[test.id][section.id].subsections[subsection.id]
      ) ?? 0;
      const max = getSubsectionMax(section, subsection, totals.fallbackPerSubMax);
      const weight = getSubsectionWeight(subsection);
      if (max <= 0 || weight <= 0) {
        return sum;
      }
      return sum + (value / max) * weight;
    }, 0);
    const averageRatio = weightedRatioSum / totals.totalWeight;
    return averageRatio * totals.totalMax;
  }

  return parseNumber(student.scores[test.id][section.id].direct) ?? 0;
}

function getFinalScore(student, test, version) {
  if (!test) {
    return null;
  }
  const targetVersion =
    version ??
    getVersionById(
      test,
      getStudentVersionId(student, test.id, getDefaultVersion(test)?.id)
    );
  const sections = targetVersion?.sections ?? [];
  let weightedSum = 0;
  let weightedMaxSum = 0;

  sections.forEach((section) => {
    const score = getSectionScore(student, test, section);
    const weight = getSectionWeight(section) ?? 0;
    const max = getSectionMax(section) ?? 0;
    if (weight > 0 && max > 0) {
      weightedSum += score * weight;
      weightedMaxSum += max * weight;
    }
  });

  if (weightedMaxSum === 0) {
    return null;
  }

  const baseScore = (weightedSum * 10) / weightedMaxSum;

  // Bonus/malus della spunta ⌛ (solo se lo studente ha già almeno un voto inserito)
  const checkBonus = getStudentCheckBonus(student, test);
  if (checkBonus !== 0 && hasAnyScoreEntered(student, test, targetVersion)) {
    return Math.min(10, Math.max(0, baseScore + checkBonus));
  }
  return baseScore;
}

/**
 * True se lo studente ha almeno un voto inserito (in una qualsiasi
 * sezione/sottosezione) per questa verifica/versione.
 * Usata SOLO per la grafica: distingue "non ancora valutato" (grigio)
 * da "valutato con un voto basso" (rosso). getFinalScore() e il calcolo
 * pesato non vengono toccati in nessun caso.
 */
function hasAnyScoreEntered(student, test, version) {
  if (!test || !version) return false;
  const sections = version.sections ?? [];
  const testScores = student.scores?.[test.id];
  if (!testScores) return false;
  return sections.some((section) => {
    const sectionScores = testScores[section.id];
    if (!sectionScores) return false;
    if (Array.isArray(section.subsections) && section.subsections.length > 0) {
      return section.subsections.some(
        (sub) => parseNumber(sectionScores.subsections?.[sub.id]) != null
      );
    }
    return parseNumber(sectionScores.direct) != null;
  });
}

// Verifica se un test ha almeno un voto in una classe
function testHasGradesInClass(test, selectedClass) {
  if (!test || !selectedClass) {
    return false;
  }
  // Controlla se almeno uno studente della classe ha un voto per questo test
  return selectedClass.students.some((student) => {
    const finalScore = getFinalScore(student, test);
    return finalScore !== null && finalScore > 0;
  });
}

// Trova su quale intestazione di sezione cade la x del mouse (e se in metà destra).
function findSectionDropTarget(cells, x) {
  for (const cell of cells) {
    const r = cell.th.getBoundingClientRect();
    if (x >= r.left && x <= r.right) {
      return { cell, after: x > r.left + r.width / 2 };
    }
  }
  return null;
}

function removeSectionScores(sectionId, testId) {
  if (!testId) {
    return;
  }
  state.classes.forEach((classItem) => {
    classItem.students.forEach((student) => {
      if (student.scores?.[testId]) {
        delete student.scores[testId][sectionId];
      }
    });
  });
}

function removeSubsectionScores(sectionId, subsectionId, testId) {
  if (!testId) {
    return;
  }
  state.classes.forEach((classItem) => {
    classItem.students.forEach((student) => {
      if (student.scores?.[testId]?.[sectionId]?.subsections) {
        delete student.scores[testId][sectionId].subsections[subsectionId];
      }
    });
  });
}

function formatSectionTitle(section) {
  const name = section.name || "Section";
  const sectionWeight = getSectionWeight(section);
  const sectionMax = getSectionMax(section);
  const weight = sectionWeight != null ? `w:${sectionWeight}` : "w:?";
  const max = sectionMax != null ? `max:${sectionMax}` : "max:?";
  return `${name} (${weight}, ${max})`;
}

function formatScore(score) {
  if (score === null || score === undefined) {
    return "";
  }
  return Math.round(score * 10) / 10;
}

function isLowGrade(value) {
  const numeric = parseNumber(value);
  return numeric != null && numeric < 6;
}

/**
 * Fascia colore del voto finale (solo visualizzazione — non tocca il calcolo).
 * Soglie coerenti con quelle già usate in Classroom Manager per i gruppi:
 * <6 insufficiente, 6–6.9 sufficiente, ≥7 buono/ottimo.
 */
function gradeTierClass(value) {
  const numeric = parseNumber(value);
  if (numeric == null) return "";
  if (numeric < 6) return "grade-tier-bad";
  if (numeric < 7) return "grade-tier-ok";
  return "grade-tier-good";
}

// =====================================================================
//  GRIGLIA DI VALUTAZIONE ("rubric")
//  Non è una struttura dati separata: le colonne SONO le stesse
//  section.subsections[] della verifica/versione selezionata (stesso
//  oggetto in memoria di renderTestTable). Aggiungere/rinominare/eliminare
//  una colonna qui muta lo stesso array, quindi Valutazione la vede
//  automaticamente al prossimo render — e viceversa.
//  L'unico dato nuovo è subsection.rubric = { "3": "testo", "4": "testo" },
//  una mappa voto→giudizio salvata sulla sottosezione stessa, quindi già
//  sincronizzata su Firebase da saveGradingToFirebase() (che scrive
//  l'intero state.tests) senza bisogno di alcun codice aggiuntivo.
// =====================================================================

function renderRubricGrid() {
  if (!rubricView || !rubricTable) return;

  rubricTestSelect.innerHTML = "";
  state.tests
    .filter((test) => !test.archived)
    .forEach((test) => {
      const option = document.createElement("option");
      option.value = test.id;
      option.textContent = test.title || "Verifica";
      if (test.id === state.selectedTestId) {
        option.selected = true;
      }
      rubricTestSelect.appendChild(option);
    });

  const selectedTest = getSelectedTest();
  rubricTable.innerHTML = "";
  if (rubricPrintTitle) rubricPrintTitle.textContent = "";

  if (!selectedTest) {
    if (rubricVersionSelect) rubricVersionSelect.innerHTML = "";
    if (rubricEmptyState) rubricEmptyState.style.display = "block";
    return;
  }
  if (rubricEmptyState) rubricEmptyState.style.display = "none";

  ensureTestVersions(selectedTest);
  ensureVersionSelections();

  rubricVersionSelect.innerHTML = "";
  selectedTest.versions.forEach((version) => {
    const option = document.createElement("option");
    option.value = version.id;
    option.textContent = version.name || "Versione";
    if (version.id === state.selectedTestVersionId) {
      option.selected = true;
    }
    rubricVersionSelect.appendChild(option);
  });

  const activeVersion =
    getVersionById(selectedTest, state.selectedTestVersionId) ??
    getDefaultVersion(selectedTest);
  if (!activeVersion) return;

  if (rubricPrintTitle) {
    rubricPrintTitle.textContent =
      `${selectedTest.title || "Verifica"} — Griglia di valutazione` +
      (activeVersion.name ? ` (${activeVersion.name})` : "");
  }

  const sections = activeVersion.sections ?? [];

  // Stessa regola di renderTestTable: ogni sezione ha almeno una sottosezione.
  sections.forEach((section) => {
    if (!Array.isArray(section.subsections)) {
      section.subsections = [];
    }
    if (section.subsections.length === 0) {
      section.subsections.push(
        createSubsection({ weight: section.weight, max: section.max }, `${section.name}1`)
      );
      saveState();
    }
  });

  // Quante righe di voto servono: dalla colonna col max più alto.
  let globalMaxRow = 0;
  sections.forEach((section) => {
    const fallbackPerSub = getSectionTotals(section).fallbackPerSubMax;
    section.subsections.forEach((sub) => {
      const max = getSubsectionMax(section, sub, fallbackPerSub) ?? 0;
      globalMaxRow = Math.max(globalMaxRow, Math.ceil(max));
    });
  });

  // ── Intestazione: stessa struttura a due righe di Valutazione (sezione + sottosezioni) ──
  const thead = document.createElement("thead");
  const headerRow = document.createElement("tr");
  const subHeaderRow = document.createElement("tr");

  const voteHeader = document.createElement("th");
  voteHeader.textContent = "Voto";
  voteHeader.classList.add("student-col", "rubric-vote-col");
  voteHeader.rowSpan = 2;
  headerRow.appendChild(voteHeader);

  sections.forEach((section) => {
    const fallbackPerSub = getSectionTotals(section).fallbackPerSubMax;

    const sectionTh = document.createElement("th");
    sectionTh.colSpan = section.subsections.length;
    const sectionWrap = document.createElement("div");
    sectionWrap.classList.add("section-header-cell");
    const sectionLabel = document.createElement("span");
    sectionLabel.textContent = section.name || "Sezione";
    sectionWrap.appendChild(sectionLabel);
    sectionTh.appendChild(sectionWrap);
    headerRow.appendChild(sectionTh);

    section.subsections.forEach((sub, idx) => {
      const isLast = idx === section.subsections.length - 1;
      const subTh = document.createElement("th");
      subTh.classList.add("subheader");
      if (isLast) subTh.classList.add("section-divider");

      const subWrap = document.createElement("div");
      subWrap.classList.add("subheader-cell");

      const subName = document.createElement("input");
      subName.type = "text";
      subName.value = sub.name || "Sub";
      subName.title = "Nome colonna (sincronizzato con Valutazione)";
      subName.addEventListener("change", (e) => {
        sub.name = e.target.value;
        saveState();
        renderRubricGrid();
      });
      subWrap.appendChild(subName);

      const maxBadge = document.createElement("span");
      maxBadge.className = "rubric-max-badge";
      maxBadge.textContent = `/${getSubsectionMax(section, sub, fallbackPerSub)}`;
      maxBadge.title = "Voto massimo di questa colonna (si modifica in Valutazione)";
      subWrap.appendChild(maxBadge);

      // Aggiungere/eliminare colonne è possibile solo da "Valutazione":
      // qui in griglia si può solo rinominare (vedi subName sopra).

      subTh.appendChild(subWrap);
      subHeaderRow.appendChild(subTh);
    });
  });

  thead.appendChild(headerRow);
  thead.appendChild(subHeaderRow);
  rubricTable.appendChild(thead);

  // ── Corpo: una riga per ogni voto possibile, da 0 al massimo tra le colonne ──
  const tbody = document.createElement("tbody");
  for (let voteValue = 0; voteValue <= globalMaxRow; voteValue++) {
    const row = document.createElement("tr");

    const voteTd = document.createElement("td");
    voteTd.classList.add("rubric-vote-cell");
    voteTd.textContent = voteValue;
    voteTd.title = "Clicca per selezionare tutta la riga (Shift+Click per più righe), poi Ctrl+C";
    initRubricRowHeader(voteTd, voteValue);
    row.appendChild(voteTd);

    let colIndex = 0;
    sections.forEach((section) => {
      const fallbackPerSub = getSectionTotals(section).fallbackPerSubMax;
      section.subsections.forEach((sub, idx) => {
        const isLast = idx === section.subsections.length - 1;
        const td = document.createElement("td");
        td.classList.add("rubric-cell");
        if (isLast) td.classList.add("section-divider");
        td.dataset.row = voteValue;
        td.dataset.col = colIndex++;
        if (rubricSelection.cells.has(`${voteValue}:${td.dataset.col}`)) {
          td.classList.add("rubric-cell-selected");
        }
        initRubricCellSelection(td);

        const subMax = getSubsectionMax(section, sub, fallbackPerSub) ?? 0;
        if (voteValue > subMax) {
          // Voto non raggiungibile in questa colonna: cella disattivata.
          td.classList.add("rubric-cell-disabled");
          td.textContent = "—";
        } else {
          if (!sub.rubric || typeof sub.rubric !== "object") {
            sub.rubric = {};
          }
          // Textarea (non input) così il testo va a capo e la cella cresce
          // in altezza con il contenuto.
          const input = document.createElement("textarea");
          input.rows = 1;
          input.className = "rubric-input";
          input.placeholder = "Giudizio…";
          input.value = sub.rubric[voteValue] ?? "";
          input.addEventListener("input", () => autoResizeRubricInput(input));
          input.addEventListener("change", (e) => {
            const val = e.target.value;
            if (val.trim()) {
              sub.rubric[voteValue] = val;
            } else {
              delete sub.rubric[voteValue];
            }
            saveState();
          });
          td.appendChild(input);
        }
        row.appendChild(td);
      });
    });

    tbody.appendChild(row);
  }
  rubricTable.appendChild(tbody);
  rubricTable.querySelectorAll("textarea.rubric-input").forEach(autoResizeRubricInput);
}

// ── Stampa della griglia: un solo foglio A4 orizzontale ──
//  Si costruisce una tabella pulita (senza campi di testo) direttamente nel
//  body; i voti 0–4 escono come righe sottili e il corpo del testo si riduce
//  finché tutto sta nella pagina.
function removeRubricSheet() {
  document.getElementById("rubricPrintSheet")?.remove();
  document.getElementById("rubricPageStyle")?.remove();
  document.body.classList.remove("printing-rubric");
}

function buildRubricSheet(version, title) {
  const make = (tag, text, className) => {
    const el = document.createElement(tag);
    if (text != null) el.textContent = text;
    if (className) el.className = className;
    return el;
  };
  const sheet = make("div");
  sheet.id = "rubricPrintSheet";
  sheet.appendChild(make("h1", title));

  const table = make("table");
  const columns = getRubricColumns();
  const colgroup = make("colgroup");
  colgroup.appendChild(make("col", null, "rps-vote-col"));
  columns.forEach(() => colgroup.appendChild(make("col")));
  table.appendChild(colgroup);

  const thead = make("thead");
  const sectionRow = make("tr");
  const subRow = make("tr");
  const voteTh = make("th", "Voto");
  voteTh.rowSpan = 2;
  sectionRow.appendChild(voteTh);
  const dividers = new Set(); // colonne che chiudono una sezione
  let count = 0;
  (version.sections ?? []).forEach((section) => {
    const subs = section.subsections ?? [];
    if (!subs.length) return;
    const th = make("th", section.name || "Sezione", "rps-divider");
    th.colSpan = subs.length;
    sectionRow.appendChild(th);
    subs.forEach((sub) => {
      const max = columns[count]?.max;
      subRow.appendChild(make("th", `${sub.name || "Sub"} /${max}`, "rps-sub"));
      count++;
    });
    subRow.lastChild.classList.add("rps-divider");
    dividers.add(count - 1);
  });
  thead.append(sectionRow, subRow);
  table.appendChild(thead);

  const tbody = make("tbody");
  const topVote = Math.max(0, ...columns.map((c) => Math.ceil(c.max)));
  for (let vote = 0; vote <= topVote; vote++) {
    const row = make("tr", null, vote <= 4 ? "rps-low" : "");
    row.appendChild(make("th", vote));
    columns.forEach((column, col) => {
      const text = vote > column.max ? "—" : getRubricValue(vote, col);
      row.appendChild(make("td", text, dividers.has(col) ? "rps-divider" : ""));
    });
    tbody.appendChild(row);
  }
  table.appendChild(tbody);
  sheet.appendChild(table);
  return sheet;
}

function printRubricSheet() {
  commitActiveRubricInput();
  removeRubricSheet();
  const test = getSelectedTest();
  if (!test) return;
  const version = getVersionById(test, state.selectedTestVersionId) ?? getDefaultVersion(test);
  if (!version) return;

  const pageStyle = document.createElement("style");
  pageStyle.id = "rubricPageStyle";
  pageStyle.textContent = "@page { size: A4 landscape; margin: 7mm; }";
  document.head.appendChild(pageStyle);

  const sheet = buildRubricSheet(version, rubricPrintTitle?.textContent || "Griglia di valutazione");
  document.body.appendChild(sheet);
  document.body.classList.add("printing-rubric");

  // Area utile: 283 × 196 mm (con un piccolo margine di sicurezza in altezza).
  const maxHeight = (190 * 96) / 25.4;
  let size = 10;
  sheet.style.fontSize = `${size}pt`;
  while (sheet.offsetHeight > maxHeight && size > 4) {
    size -= 0.25;
    sheet.style.fontSize = `${size}pt`;
  }
  window.print();
}

/** Adatta l'altezza della cella al testo (fallback dove manca `field-sizing: content`). */
function autoResizeRubricInput(textarea) {
  if (window.CSS && CSS.supports && CSS.supports("field-sizing", "content")) return;
  textarea.style.height = "auto";
  if (textarea.scrollHeight > 0) textarea.style.height = `${textarea.scrollHeight + 2}px`;
}

// ── Griglia: selezione multipla e copia/incolla (stile Excel) ──
//  - Trascina da una cella all'altra, Shift+Click, Ctrl+Click: seleziona celle
//  - Click sul numero del voto (Shift+Click per più righe): righe intere
//  - Ctrl+C / Ctrl+X / Canc sulla selezione; Ctrl+V incolla dalla cella in
//    alto a sinistra della selezione (o da quella in cui si sta scrivendo).
//  Negli appunti di sistema va testo separato da tabulazioni (celle con a
//  capo tra virgolette, come Excel): si incolla anche in un'altra verifica,
//  in Excel/Fogli, o da Excel/Fogli nella griglia.

function rubricCellKey(row, col) {
  return `${row}:${col}`;
}

function getRubricCellTd(row, col) {
  return rubricTable.querySelector(`td.rubric-cell[data-row="${row}"][data-col="${col}"]`);
}

function getRubricColCount() {
  const firstRow = rubricTable.querySelector("tbody tr");
  return firstRow ? firstRow.querySelectorAll("td.rubric-cell").length : 0;
}

function getRubricRowCount() {
  return rubricTable.querySelectorAll("tbody tr").length;
}

function clearRubricSelection() {
  rubricSelection.cells.clear();
  rubricTable.querySelectorAll("td.rubric-cell-selected").forEach((td) => td.classList.remove("rubric-cell-selected"));
}

function addRubricCellToSelection(row, col) {
  rubricSelection.cells.add(rubricCellKey(row, col));
  const td = getRubricCellTd(row, col);
  if (td) td.classList.add("rubric-cell-selected");
}

function selectRubricRange(from, to) {
  clearRubricSelection();
  const [r1, r2] = [Math.min(from.row, to.row), Math.max(from.row, to.row)];
  const [c1, c2] = [Math.min(from.col, to.col), Math.max(from.col, to.col)];
  for (let r = r1; r <= r2; r++) {
    for (let c = c1; c <= c2; c++) addRubricCellToSelection(r, c);
  }
}

function getRubricTdCoords(td) {
  return { row: Number(td.dataset.row), col: Number(td.dataset.col) };
}

/** Selezione con il mouse su una cella giudizio (anche su quelle disattivate). */
function initRubricCellSelection(td) {
  td.addEventListener("mousedown", (event) => {
    if (event.button !== 0) return;
    const coords = getRubricTdCoords(td);

    if (event.shiftKey && rubricSelection.anchor) {
      event.preventDefault();
      selectRubricRange(rubricSelection.anchor, coords);
      return;
    }
    if (event.ctrlKey || event.metaKey) {
      event.preventDefault();
      const key = rubricCellKey(coords.row, coords.col);
      if (rubricSelection.cells.has(key)) {
        rubricSelection.cells.delete(key);
        td.classList.remove("rubric-cell-selected");
      } else {
        addRubricCellToSelection(coords.row, coords.col);
      }
      rubricSelection.anchor = coords;
      return;
    }

    // Click semplice: si scrive nella cella; la selezione multipla parte
    // solo se, tenendo premuto, si passa su un'altra cella.
    clearRubricSelection();
    rubricSelection.anchor = coords;
    rubricSelection.isSelecting = true;
    const onMouseUp = () => {
      rubricSelection.isSelecting = false;
      document.removeEventListener("mouseup", onMouseUp);
    };
    document.addEventListener("mouseup", onMouseUp);
  });

  td.addEventListener("mouseover", () => {
    if (!rubricSelection.isSelecting || !rubricSelection.anchor) return;
    const coords = getRubricTdCoords(td);
    const { anchor } = rubricSelection;
    if (coords.row === anchor.row && coords.col === anchor.col && rubricSelection.cells.size === 0) return;
    selectRubricRange(anchor, coords);
    // Durante il trascinamento non si deve selezionare testo dentro le celle.
    const sel = window.getSelection && window.getSelection();
    if (sel) sel.removeAllRanges();
    if (document.activeElement && document.activeElement.classList.contains("rubric-input")) {
      const ta = document.activeElement;
      ta.setSelectionRange(ta.selectionEnd, ta.selectionEnd);
    }
  });
}

/** Click sul numero del voto = seleziona tutta la riga (Shift = più righe, trascinando pure). */
function initRubricRowHeader(voteTd, rowIndex) {
  const selectRows = (fromRow, toRow) => {
    const lastCol = getRubricColCount() - 1;
    if (lastCol < 0) return;
    selectRubricRange({ row: fromRow, col: 0 }, { row: toRow, col: lastCol });
  };
  voteTd.addEventListener("mousedown", (event) => {
    if (event.button !== 0) return;
    event.preventDefault();
    const fromRow = event.shiftKey && rubricSelection.anchor ? rubricSelection.anchor.row : rowIndex;
    if (!(event.shiftKey && rubricSelection.anchor)) rubricSelection.anchor = { row: rowIndex, col: 0 };
    selectRows(fromRow, rowIndex);
    // Il focus va a una cella della griglia, così Ctrl+C/Ctrl+V funzionano subito.
    const firstInput = voteTd.parentElement.querySelector("textarea.rubric-input");
    if (firstInput) firstInput.focus({ preventScroll: true });
    rubricSelection.isRowSelecting = true;
    const onMouseUp = () => {
      rubricSelection.isRowSelecting = false;
      document.removeEventListener("mouseup", onMouseUp);
    };
    document.addEventListener("mouseup", onMouseUp);
  });
  voteTd.addEventListener("mouseover", () => {
    if (!rubricSelection.isRowSelecting || !rubricSelection.anchor) return;
    selectRows(rubricSelection.anchor.row, rowIndex);
  });
}

/** Il sub (sottosezione) che corrisponde alla colonna `col` della griglia, con il suo max. */
function getRubricColumns() {
  const test = getSelectedTest();
  if (!test) return [];
  const version = getVersionById(test, state.selectedTestVersionId) ?? getDefaultVersion(test);
  const columns = [];
  (version?.sections ?? []).forEach((section) => {
    const fallbackPerSub = getSectionTotals(section).fallbackPerSubMax;
    (section.subsections ?? []).forEach((sub) => {
      columns.push({ sub, max: getSubsectionMax(section, sub, fallbackPerSub) ?? 0 });
    });
  });
  return columns;
}

function getRubricValue(row, col) {
  const column = getRubricColumns()[col];
  if (!column || row > column.max) return "";
  return column.sub.rubric?.[row] ?? "";
}

/** Scrive un giudizio; ritorna true se la cella esiste ed è modificabile. */
function setRubricValue(columns, row, col, value) {
  const column = columns[col];
  if (!column || row > column.max) return false;
  if (!column.sub.rubric || typeof column.sub.rubric !== "object") column.sub.rubric = {};
  if (String(value).trim()) {
    column.sub.rubric[row] = value;
  } else {
    delete column.sub.rubric[row];
  }
  return true;
}

/** Rettangolo della selezione: { r1, r2, c1, c2 } oppure null. */
function getRubricSelectionBounds() {
  if (rubricSelection.cells.size === 0) return null;
  const coords = Array.from(rubricSelection.cells).map((k) => k.split(":").map(Number));
  return {
    r1: Math.min(...coords.map((c) => c[0])),
    r2: Math.max(...coords.map((c) => c[0])),
    c1: Math.min(...coords.map((c) => c[1])),
    c2: Math.max(...coords.map((c) => c[1])),
  };
}

/** Testo separato da tabulazioni, celle con a capo/tab/virgolette tra virgolette (come Excel). */
function rubricGridToTsv(grid) {
  const quote = (value) =>
    /[\t\n\r"]/.test(value) ? `"${value.replace(/"/g, '""')}"` : value;
  return grid.map((row) => row.map(quote).join("\t")).join("\n");
}

function parseRubricTsv(text) {
  const rows = [];
  let row = [];
  let cell = "";
  let inQuotes = false;
  const src = text.replace(/\r\n?/g, "\n").replace(/\n$/, "");
  for (let i = 0; i < src.length; i++) {
    const ch = src[i];
    if (inQuotes) {
      if (ch === '"' && src[i + 1] === '"') {
        cell += '"';
        i++;
      } else if (ch === '"') {
        inQuotes = false;
      } else {
        cell += ch;
      }
    } else if (ch === '"' && cell === "") {
      inQuotes = true;
    } else if (ch === "\t") {
      row.push(cell);
      cell = "";
    } else if (ch === "\n") {
      row.push(cell);
      rows.push(row);
      row = [];
      cell = "";
    } else {
      cell += ch;
    }
  }
  row.push(cell);
  rows.push(row);
  return rows;
}

function copyRubricSelection() {
  const bounds = getRubricSelectionBounds();
  if (!bounds) return null;
  const grid = [];
  for (let r = bounds.r1; r <= bounds.r2; r++) {
    const line = [];
    for (let c = bounds.c1; c <= bounds.c2; c++) {
      line.push(rubricSelection.cells.has(rubricCellKey(r, c)) ? getRubricValue(r, c) : "");
    }
    grid.push(line);
  }
  rubricSelection.clipboard = { text: rubricGridToTsv(grid), grid };
  return rubricSelection.clipboard;
}

/** Chiude la cella in cui si sta scrivendo (il "change" salva il testo) prima di ridisegnare. */
function commitActiveRubricInput() {
  const el = document.activeElement;
  if (el && el.classList && el.classList.contains("rubric-input")) el.blur();
}

/** Dopo un re-render: rimette il focus nella prima cella selezionata, così Ctrl+C/V continuano a funzionare. */
function focusRubricSelectionStart() {
  const bounds = getRubricSelectionBounds();
  if (!bounds) return;
  const td = getRubricCellTd(bounds.r1, bounds.c1);
  const ta = td && td.querySelector("textarea.rubric-input");
  if (ta) ta.focus({ preventScroll: true });
}

function clearRubricSelectedCells() {
  commitActiveRubricInput();
  const columns = getRubricColumns();
  let changed = false;
  rubricSelection.cells.forEach((key) => {
    const [r, c] = key.split(":").map(Number);
    if (getRubricValue(r, c) !== "" && setRubricValue(columns, r, c, "")) changed = true;
  });
  if (!changed) return;
  saveState();
  renderRubricGrid();
  focusRubricSelectionStart();
}

/** Incolla `grid` dalla cella (startRow, startCol); un solo valore + più celle selezionate → lo ripete in tutte. */
function pasteRubricGrid(grid, startRow, startCol) {
  commitActiveRubricInput();
  const columns = getRubricColumns();
  const isSingleValue = grid.length === 1 && grid[0].length === 1;

  if (isSingleValue && rubricSelection.cells.size > 1) {
    rubricSelection.cells.forEach((key) => {
      const [r, c] = key.split(":").map(Number);
      setRubricValue(columns, r, c, grid[0][0]);
    });
  } else {
    const rowCount = getRubricRowCount();
    clearRubricSelection();
    grid.forEach((values, dr) => {
      const r = startRow + dr;
      if (r >= rowCount) return;
      values.forEach((value, dc) => {
        const c = startCol + dc;
        if (c >= columns.length) return;
        setRubricValue(columns, r, c, value);
        rubricSelection.cells.add(rubricCellKey(r, c)); // evidenzia l'area incollata
      });
    });
  }
  saveState();
  renderRubricGrid();
  focusRubricSelectionStart();
}

function initRubricClipboard() {
  const isRubricActive = () => rubricView.classList.contains("active") && !document.querySelector("dialog[open]");
  const activeRubricInput = () => {
    const el = document.activeElement;
    return el && el.classList && el.classList.contains("rubric-input") && rubricTable.contains(el) ? el : null;
  };
  const hasTextSelection = (ta) => ta && ta.selectionStart !== ta.selectionEnd;

  document.addEventListener("copy", (event) => handleCopy(event, false));
  document.addEventListener("cut", (event) => handleCopy(event, true));

  function handleCopy(event, isCut) {
    if (!isRubricActive() || rubricSelection.cells.size === 0) return;
    const ta = activeRubricInput();
    // Testo evidenziato dentro UNA cella (senza selezione multipla): copia normale.
    if (rubricSelection.cells.size === 1 && hasTextSelection(ta)) return;
    if (!ta && isEditableField(document.activeElement)) return;
    const copied = copyRubricSelection();
    if (!copied) return;
    event.preventDefault();
    event.clipboardData.setData("text/plain", copied.text);
    if (isCut) clearRubricSelectedCells();
  }

  document.addEventListener("paste", (event) => {
    if (!isRubricActive()) return;
    const ta = activeRubricInput();
    if (!ta && rubricSelection.cells.size === 0) return;
    if (!ta && isEditableField(document.activeElement)) return;

    const text = event.clipboardData ? event.clipboardData.getData("text/plain") : "";
    const internal = rubricSelection.clipboard;
    let grid = null;
    if (internal && text.replace(/\r\n?/g, "\n").replace(/\n$/, "") === internal.text) {
      grid = internal.grid; // copiato da una griglia (anche di un'altra verifica)
    } else if (text.includes("\t")) {
      grid = parseRubricTsv(text); // più celle da Excel/Fogli
    } else if (rubricSelection.cells.size > 1) {
      grid = [[text]]; // stesso testo in tutte le celle selezionate
    }
    if (!grid) return; // testo normale in una sola cella: incolla del browser

    let start = null;
    const bounds = getRubricSelectionBounds();
    if (bounds) {
      start = { row: bounds.r1, col: bounds.c1 };
    } else if (ta) {
      start = getRubricTdCoords(ta.closest("td"));
    }
    if (!start) return;
    event.preventDefault();
    pasteRubricGrid(grid, start.row, start.col);
  });

  document.addEventListener("keydown", (event) => {
    if (!isRubricActive() || rubricSelection.cells.size === 0) return;
    const key = event.key.toLowerCase();
    const mod = event.ctrlKey || event.metaKey;
    const ta = activeRubricInput();
    if (!ta && isEditableField(document.activeElement)) return;
    if (!mod && (key === "delete" || key === "backspace") && rubricSelection.cells.size > 1) {
      event.preventDefault();
      clearRubricSelectedCells();
    } else if (key === "escape") {
      clearRubricSelection();
    } else if (!mod && rubricSelection.cells.size > 1 && key.length === 1) {
      // Si ricomincia a scrivere: la selezione multipla non serve più.
      clearRubricSelection();
    }
  });
}

function parseNumber(value) {
  if (value === "" || value === null || value === undefined) {
    return null;
  }
  const number = Number(value);
  return Number.isNaN(number) ? null : number;
}

function ensureTestVersions(test) {
  if (!test) {
    return;
  }
  
  // Inizializza versions se non esiste
  if (!Array.isArray(test.versions)) {
    test.versions = [];
  }
  
  // Se non ha versioni, creane due (Standard e Facilitata)
  if (test.versions.length === 0) {
    const baseSections = Array.isArray(test.sections) ? test.sections : [];
    const standardVersionId = createId("ver");
    const facilitatedVersionId = createId("ver");
    
    test.versions = [
      {
        id: standardVersionId,
        name: "Standard",
        sections: JSON.parse(JSON.stringify(baseSections)), // Deep copy
      },
      {
        id: facilitatedVersionId,
        name: "Facilitata",
        sections: JSON.parse(JSON.stringify(baseSections)), // Deep copy indipendente
      },
    ];
    
    test.facilitatedVersionId = facilitatedVersionId;
  }
  // Se ha solo 1 versione, aggiungi la Facilitata
  else if (test.versions.length === 1) {
    const baseSections = Array.isArray(test.sections) ? test.sections : 
                        (test.versions[0]?.sections ? test.versions[0].sections : []);
    const facilitatedVersionId = createId("ver");
    
    test.versions.push({
      id: facilitatedVersionId,
      name: "Facilitata",
      sections: JSON.parse(JSON.stringify(baseSections)), // Deep copy indipendente
    });
    
    test.facilitatedVersionId = facilitatedVersionId;
  }
  
  // Assicura che tutte le versioni abbiano proprietà valide
  test.versions.forEach((version) => {
    if (!version.id) {
      version.id = createId("ver");
    }
    if (!version.name) {
      version.name = "Versione";
    }
    if (!Array.isArray(version.sections)) {
      version.sections = [];
    }
  });
  
  // Se non c'è una versione facilitata assegnata, usane una
  if (!test.facilitatedVersionId) {
    test.facilitatedVersionId = test.versions[1]?.id ?? test.versions[0]?.id ?? null;
  }
}

function ensureVersionSelections() {
  const selectedTest = getSelectedTest();
  if (!selectedTest) {
    return;
  }
  ensureTestVersions(selectedTest);
  const versions = selectedTest.versions;
  if (
    !state.selectedTestVersionId ||
    !versions.some((version) => version.id === state.selectedTestVersionId)
  ) {
    state.selectedTestVersionId = versions[0]?.id ?? null;
  }
  if (
    !state.selectedConfigVersionId ||
    !versions.some((version) => version.id === state.selectedConfigVersionId)
  ) {
    state.selectedConfigVersionId = versions[0]?.id ?? null;
  }
}

function getVersionById(test, versionId) {
  if (!test || !versionId) {
    return null;
  }
  return test.versions?.find((version) => version.id === versionId) ?? null;
}

function getDefaultVersion(test) {
  if (!test) {
    return null;
  }
  ensureTestVersions(test);
  return test.versions[0] ?? null;
}

function getFacilitatedVersionId(test) {
  if (!test) {
    return null;
  }
  ensureTestVersions(test);
  if (!test.facilitatedVersionId) {
    test.facilitatedVersionId =
      test.versions[1]?.id ?? test.versions[0]?.id ?? null;
  }
  return test.facilitatedVersionId;
}

function getStudentVersionId(student, testId, fallbackVersionId) {
  if (!student) {
    return fallbackVersionId ?? null;
  }
  if (!student.testVersions) {
    student.testVersions = {};
  }
  return student.testVersions[testId] ?? fallbackVersionId ?? null;
}

function setStudentVersionId(student, testId, versionId) {
  if (!student) {
    return;
  }
  if (!student.testVersions) {
    student.testVersions = {};
  }
  student.testVersions[testId] = versionId;
}

function createVersionFrom(baseVersion, test) {
  const existingNames = (test?.versions ?? []).map((version) => version.name);
  const suggestedName = existingNames.includes("Facilitata")
    ? `Versione ${existingNames.length + 1}`
    : "Facilitata";

  return {
    id: createId("ver"),
    name: suggestedName,
    sections: cloneSections(baseVersion?.sections ?? []),
  };
}

function cloneSections(sections) {
  return sections.map((section) => ({
    id: createId("sec"),
    name: section.name,
    weight: section.weight,
    max: section.max,
    flat: Boolean(section.flat),
    subsections: (section.subsections ?? []).map((subsection) => ({
      id: createId("sub"),
      name: subsection.name,
      category: subsection.category ?? "",
      weight: subsection.weight,
      max: subsection.max,
    })),
  }));
}

function createSection(letter = "A") {
  return {
    id: createId("sec"),
    name: letter,
    weight: 1,
    max: 10,
    subsections: [createSubsection(null, `${letter}1`)],
  };
}

// Ricostruisce le <option> di un <select> di competenza dalla lista
// personalizzabile in Impostazioni (state.settings.subsectionCategories),
// più "—" per "nessuna". Se il valore attuale non è più nella lista (perché
// rimosso dalle Impostazioni dopo essere stato usato), lo tiene comunque
// come opzione finché non viene cambiato manualmente, così non si perde
// silenziosamente la categorizzazione già fatta.
function populateCategorySelect(selectEl, currentValue) {
  const options = Array.isArray(state.settings?.subsectionCategories)
    ? [...state.settings.subsectionCategories]
    : [...DEFAULT_SUBSECTION_CATEGORIES];
  if (currentValue && !options.includes(currentValue)) options.push(currentValue);
  selectEl.innerHTML = "";
  const noneOpt = document.createElement("option");
  noneOpt.value = "";
  noneOpt.textContent = "—";
  selectEl.appendChild(noneOpt);
  options.forEach((opt) => {
    const o = document.createElement("option");
    o.value = opt;
    o.textContent = opt;
    selectEl.appendChild(o);
  });
  selectEl.value = currentValue || "";
}

function createSubsection(base = null, name = null) {
  return {
    id: createId("sub"),
    name: name ?? "Sub",
    category: base?.category ?? "",
    weight: parseNumber(base?.weight) ?? 1,
    max: parseNumber(base?.max) ?? 10,
  };
}

function getSubsectionWeight(subsection) {
  return parseNumber(subsection?.weight) ?? 1;
}

function getSectionTotals(section) {
  const subsections = section?.subsections ?? [];
  const fallbackMax = parseNumber(section?.max) ?? 0;
  const fallbackPerSub = subsections.length > 0 ? fallbackMax / subsections.length : 0;
  return subsections.reduce(
    (totals, subsection) => {
      totals.totalWeight += getSubsectionWeight(subsection);
      totals.totalMax += getSubsectionMax(section, subsection, fallbackPerSub);
      return totals;
    },
    { totalWeight: 0, totalMax: 0, fallbackPerSubMax: fallbackPerSub }
  );
}

function getSubsectionMax(section, subsection, fallbackPerSub = null) {
  const explicitMax = parseNumber(subsection?.max);
  if (explicitMax != null) {
    return explicitMax;
  }
  if (fallbackPerSub != null) {
    return fallbackPerSub;
  }
  const fallbackMax = parseNumber(section?.max) ?? 0;
  const count = section?.subsections?.length ?? 0;
  return count > 0 ? fallbackMax / count : 0;
}

function getSectionWeight(section) {
  if (section?.subsections?.length) {
    return getSectionTotals(section).totalWeight;
  }
  return parseNumber(section?.weight) ?? 1;
}

function getSectionMax(section) {
  if (section?.subsections?.length) {
    return getSectionTotals(section).totalMax;
  }
  return parseNumber(section?.max) ?? null;
}

function createStudent() {
  return {
    id: createId("stu"),
    name: "New Student",
    scores: {},
    testVersions: {},
    parentConfig: {},
  };
}

function createTest(title, subject, category) {
  const standardVersionId = createId("ver");
  const facilitatedVersionId = createId("ver");
  const baseVersion = {
    id: standardVersionId,
    name: "Standard",
    sections: [createSection("A")],
  };
  const facilitatedVersion = {
    id: facilitatedVersionId,
    name: "Facilitata",
    sections: [createSection("A")],
  };
  return {
    id: createId("test"),
    title: title || "Nuova verifica",
    subject: subject || "",
    categories: category ? [category] : [],
    classIds: [],
    classDates: {},
    versions: [baseVersion, facilitatedVersion],
    facilitatedVersionId: facilitatedVersionId,
  };
}

// ── Riuso verifiche archiviate come modello ─────────────────────────────────

function cloneSectionWithNewIds(section) {
  return {
    ...section,
    id: createId("sec"),
    subsections: (section.subsections || []).map((sub) => ({ ...sub, id: createId("sub") })),
  };
}

function cloneVersionWithNewIds(version) {
  return {
    id: createId("ver"),
    name: version.name,
    sections: (version.sections || []).map(cloneSectionWithNewIds),
  };
}

/**
 * Crea una nuova verifica clonando struttura, sezioni e pesi da una verifica
 * archiviata (id/versioni/sezioni rigenerati, nessun voto/classe collegati).
 * Titolo/materia/categoria passati dal form hanno sempre la precedenza.
 */
function buildTestFromTemplate(archivedTest, title, subject, category) {
  const versions = (archivedTest.versions && archivedTest.versions.length)
    ? archivedTest.versions.map(cloneVersionWithNewIds)
    : [
        { id: createId("ver"), name: "Standard", sections: [createSection("A")] },
        { id: createId("ver"), name: "Facilitata", sections: [createSection("A")] },
      ];

  // Prova a mantenere quale versione clonata corrisponde a quella "facilitata"
  const oldFacilitatedIdx = (archivedTest.versions || []).findIndex(
    (v) => v.id === archivedTest.facilitatedVersionId
  );
  const facilitatedVersionId =
    oldFacilitatedIdx >= 0 ? versions[oldFacilitatedIdx].id : versions[versions.length - 1]?.id;

  return {
    id: createId("test"),
    title: title || archivedTest.title || "Nuova verifica",
    subject: subject || archivedTest.subject || "",
    categories: category ? [category] : (archivedTest.categories || []),
    classIds: [],
    classDates: {},
    versions,
    facilitatedVersionId,
    checkboxLabel: archivedTest.checkboxLabel,
    checkBonus: archivedTest.checkBonus ?? 0,
  };
}

/**
 * Mostra/nasconde, in cima alla dialog "Nuova verifica", l'avviso che la si
 * sta creando a partire da una verifica archiviata. null = nessun avviso.
 */
function setDuplicateFromHint(sourceTest) {
  const form = document.getElementById("newTestForm");
  if (!form) return;
  let hint = document.getElementById("duplicateFromHint");
  if (!sourceTest) {
    if (hint) hint.style.display = "none";
    return;
  }
  if (!hint) {
    hint = document.createElement("p");
    hint.id = "duplicateFromHint";
    hint.className = "duplicate-from-hint";
    const h3 = form.querySelector("h3");
    (h3 || form).insertAdjacentElement("afterend", hint);
  }
  hint.textContent = `📋 Duplicata da "${sourceTest.title || "verifica archiviata"}": stessa struttura, nessun voto e nessuna classe collegati.`;
  hint.style.display = "";
}

/**
 * Apre la dialog "Nuova verifica" pronta a clonare la struttura (sezioni,
 * pesi, versioni) della verifica archiviata cliccata — senza voti né classi,
 * così si può riusarla con le classi di quest'anno (es. "to be test" di
 * un'altra annata, riassegnato alle prime).
 */
function duplicateArchivedTest(test) {
  const newTestDialog = document.getElementById("newTestDialog");
  const newTestNameInput = document.getElementById("newTestNameInput");
  const newTestSubjectInput = document.getElementById("newTestSubjectInput");
  const newTestCategoryInputEl = document.getElementById("newTestCategoryInput");
  if (!newTestDialog || !newTestNameInput) return;

  newTestNameInput.value = test.title || "";
  newTestSubjectInput.value = test.subject || "";
  if (newTestCategoryInputEl) newTestCategoryInputEl.value = (test.categories || [])[0] || "";

  _selectedArchivedTestTemplate = test;
  refreshArchivedTestPicker(); // non tocca _selectedArchivedTestTemplate: resetta solo l'elenco a parte
  setDuplicateFromHint(test);
  refreshNewTestClassesField(); // nessuna classe pre-spuntata: si scelgono quelle di quest'anno
  refreshSuggestions();
  newTestDialog.showModal();
  newTestNameInput.focus();
  newTestNameInput.select();
}

// _selectedArchivedTestTemplate e _archivedTestPickerBuilt sono dichiarate
// in cima al file (prima di init()).

/**
 * Inserisce (una sola volta) il blocco "riusa da archiviata" nel form nuova
 * verifica: un pulsante che apre/chiude un piccolo pannello con il menu a
 * tendina, così di default il form resta pulito e le verifiche archiviate si
 * vedono solo cliccando.
 */
function ensureArchivedTestPicker() {
  const form = document.getElementById("newTestForm");
  if (!form || _archivedTestPickerBuilt) return;

  const wrap = document.createElement("div");
  wrap.className = "field archived-test-picker";
  wrap.id = "archivedTestPickerField";

  const toggleBtn = document.createElement("button");
  toggleBtn.type = "button";
  toggleBtn.id = "archivedTestToggleBtn";
  toggleBtn.className = "archived-test-toggle-btn";
  wrap.appendChild(toggleBtn);

  const content = document.createElement("div");
  content.id = "archivedTestPickerContent";
  content.className = "archived-test-content";

  const row = document.createElement("div");
  row.className = "archived-test-row";

  const select = document.createElement("select");
  select.id = "archivedTestTemplateSelect";
  row.appendChild(select);

  const clearBtn = document.createElement("button");
  clearBtn.type = "button";
  clearBtn.className = "btn btn-secondary btn-small";
  clearBtn.textContent = "Nessuna";
  clearBtn.addEventListener("click", () => {
    select.value = "";
    _selectedArchivedTestTemplate = null;
  });
  row.appendChild(clearBtn);
  content.appendChild(row);

  const hint = document.createElement("small");
  hint.className = "archived-test-hint";
  hint.textContent = "Riprende titolo, materia, sezioni e pesi dalla verifica scelta: potrai comunque modificare tutto prima di creare.";
  content.appendChild(hint);

  wrap.appendChild(content);

  const setToggleLabel = (open) => {
    toggleBtn.textContent = open
      ? "📦 Riusa da una verifica archiviata ▲"
      : "📦 Riusa da una verifica archiviata ▾";
  };
  setToggleLabel(false);

  toggleBtn.addEventListener("click", () => {
    const isOpen = content.classList.contains("open");
    content.classList.toggle("open", !isOpen);
    setToggleLabel(!isOpen);
  });

  select.addEventListener("change", () => {
    const archivedId = select.value;
    _selectedArchivedTestTemplate = (state.archivedTests || []).find((t) => t.id === archivedId) || null;
    if (_selectedArchivedTestTemplate) {
      const nameInput = document.getElementById("newTestNameInput");
      const subjectInput = document.getElementById("newTestSubjectInput");
      const catInput = document.getElementById("newTestCategoryInput");
      if (nameInput) nameInput.value = _selectedArchivedTestTemplate.title || "";
      if (subjectInput) subjectInput.value = _selectedArchivedTestTemplate.subject || "";
      if (catInput) catInput.value = (_selectedArchivedTestTemplate.categories || [])[0] || "";
    }
  });

  form.insertBefore(wrap, form.firstChild);
  _archivedTestPickerBuilt = true;
}

/**
 * Aggiorna le opzioni del selettore "riusa da archiviata": nascosto se non ci
 * sono verifiche archiviate, sempre richiuso all'apertura della dialog.
 * Le opzioni sono raggruppate per anno (1ª, 2ª, 3ª...) in base a quali classi
 * usavano quella verifica al momento dell'archiviazione, e in ordine
 * cronologico all'interno di ciascun gruppo.
 */
function refreshArchivedTestPicker() {
  ensureArchivedTestPicker();
  const wrap = document.getElementById("archivedTestPickerField");
  const toggleBtn = document.getElementById("archivedTestToggleBtn");
  const content = document.getElementById("archivedTestPickerContent");
  const select = document.getElementById("archivedTestTemplateSelect");
  if (!wrap || !select || !content || !toggleBtn) return;

  const archived = state.archivedTests || [];
  if (!archived.length) {
    wrap.style.display = "none";
    return;
  }
  wrap.style.display = "";
  content.classList.remove("open");
  toggleBtn.textContent = "📦 Riusa da una verifica archiviata ▾";

  select.innerHTML = "";
  const emptyOpt = document.createElement("option");
  emptyOpt.value = "";
  emptyOpt.textContent = "— Nessuna (verifica vuota) —";
  select.appendChild(emptyOpt);

  // Raggruppa per anno (salvato in yearLevels al momento dell'archiviazione,
  // in Classroom Manager); le verifiche senza anno riconosciuto vanno in "Altro".
  // Una verifica usata su più anni compare in più gruppi.
  const groups = new Map();
  archived.forEach((t) => {
    const levels = Array.isArray(t.yearLevels) && t.yearLevels.length ? t.yearLevels : [null];
    levels.forEach((lvl) => {
      const key = lvl ? String(lvl) : "altro";
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(t);
    });
  });

  const sortedKeys = Array.from(groups.keys()).sort((a, b) => {
    if (a === "altro") return 1;
    if (b === "altro") return -1;
    return parseInt(a, 10) - parseInt(b, 10);
  });

  sortedKeys.forEach((key) => {
    const optgroup = document.createElement("optgroup");
    optgroup.label = key === "altro" ? "Altro / classe non specificata" : `Classi ${key}ª`;
    groups.get(key)
      .slice()
      // Ordine cronologico (dalla più vecchia alla più recente) dentro al gruppo
      .sort((a, b) => (a.archivedAt || "").localeCompare(b.archivedAt || ""))
      .forEach((t) => {
        const opt = document.createElement("option");
        opt.value = t.id;
        const yearLabel = t.schoolYearLabel ? ` (${t.schoolYearLabel})` : "";
        opt.textContent = `${t.title || "Verifica"}${t.subject ? " — " + t.subject : ""}${yearLabel}`;
        optgroup.appendChild(opt);
      });
    select.appendChild(optgroup);
  });

  select.value = "";
}

// ── Classi di destinazione della nuova verifica ─────────────────────────────
// (_newTestClassesFieldBuilt è dichiarata in cima al file, prima di init())

/** Inserisce (una sola volta) la checklist "per quali classi" nel form nuova verifica. */
function ensureNewTestClassesField() {
  const form = document.getElementById("newTestForm");
  if (!form || _newTestClassesFieldBuilt) return;

  const wrap = document.createElement("div");
  wrap.className = "field new-test-target-classes";
  wrap.id = "newTestTargetClassesField";

  const label = document.createElement("label");
  label.textContent = "Per quali classi è pensata questa verifica";
  wrap.appendChild(label);

  const list = document.createElement("div");
  list.id = "newTestTargetClassesList";
  list.className = "new-test-target-classes-list";
  wrap.appendChild(list);

  const error = document.createElement("p");
  error.id = "newTestTargetClassesError";
  error.className = "new-test-target-classes-error";
  error.textContent = "Seleziona almeno una classe.";
  wrap.appendChild(error);

  const anchor = document.getElementById("archivedTestPickerField");
  if (anchor && anchor.parentNode === form) {
    anchor.after(wrap);
  } else {
    form.insertBefore(wrap, form.firstChild);
  }
  _newTestClassesFieldBuilt = true;
}

/** Ricostruisce la checklist classi (tutte deselezionate) con le classi attuali. */
function refreshNewTestClassesField() {
  ensureNewTestClassesField();
  const list = document.getElementById("newTestTargetClassesList");
  const error = document.getElementById("newTestTargetClassesError");
  if (!list) return;
  if (error) error.classList.remove("show");

  list.innerHTML = "";
  (state.classes || []).forEach((cls) => {
    const chip = document.createElement("label");
    chip.className = "new-test-target-class-chip";

    const checkbox = document.createElement("input");
    checkbox.type = "checkbox";
    checkbox.value = cls.id;
    checkbox.className = "new-test-target-class-checkbox";

    // Se per questa classe è stato scelto un colore (in Impostazioni), il chip
    // lo eredita: bordo/sfondo leggero da spuntato, colore pieno da selezionato.
    const color = getClassColor(cls.id);
    if (color) {
      chip.style.setProperty("--chip-border", color);
      chip.style.setProperty("--chip-bg", color + "22");
      chip.style.setProperty("--chip-checked-bg", color);
      chip.style.setProperty("--chip-checked-border", color);
      chip.style.setProperty("--chip-checked-text", getReadableTextColor(color));
      checkbox.style.accentColor = color;
    }

    checkbox.addEventListener("change", () => {
      chip.classList.toggle("checked", checkbox.checked);
    });
    chip.appendChild(checkbox);
    chip.appendChild(document.createTextNode(cls.name || "Classe"));
    list.appendChild(chip);
  });
}

/**
 * Se la verifica è assegnata solo ad alcune classi e la classe selezionata
 * non è tra quelle, seleziona la prima delle sue classi (così "Valuta" apre
 * direttamente una classe che svolge davvero quella verifica).
 */
function alignSelectedClassToTest(testId) {
  const test = state.tests.find((t) => t.id === testId);
  const ids = (test?.classIds || []).filter((cid) => state.classes.some((c) => c.id === cid));
  if (!ids.length || ids.includes(state.selectedClassId)) return;
  state.selectedClassId = ids[0];
}

function getCheckedNewTestClassIds() {
  return Array.from(document.querySelectorAll(".new-test-target-class-checkbox:checked")).map((cb) => cb.value);
}

/** Garantisce che i test vecchi abbiano i nuovi campi */
function ensureTestMeta(test) {
  if (!test) return;
  // Migra vecchio campo "category" (stringa) → "categories" (array)
  if (!Array.isArray(test.categories)) {
    test.categories = test.category ? test.category.split(/[,;]+/).map(s => s.trim()).filter(Boolean) : [];
    delete test.category;
  }
  if (!test.classIds)   test.classIds   = [];
  if (!test.classDates) test.classDates = {};
  if (typeof test.archived !== "boolean") test.archived = false;
  if (typeof test.parentsShowRubric !== "boolean") test.parentsShowRubric = false;
}

/** Sposta una verifica tra attive/archiviate (reversibile dallo spazio "Verifiche archiviate"). */
function setTestArchived(test, archived) {
  test.archived = !!archived;
  if (test.archived) test.archivedAt = new Date().toISOString();
  saveState();
  renderTestsList();
}

/**
 * Colore di testo leggibile (chiaro/scuro) sopra uno sfondo esadecimale dato,
 * usato per mantenere leggibili i chip colorati con i colori delle classi.
 */
function getReadableTextColor(hex) {
  if (!hex) return "#3f3f3f";
  const h = hex.replace("#", "");
  const full = h.length === 3 ? h.split("").map(c => c + c).join("") : h;
  const r = parseInt(full.substring(0, 2), 16);
  const g = parseInt(full.substring(2, 4), 16);
  const b = parseInt(full.substring(4, 6), 16);
  if ([r, g, b].some(Number.isNaN)) return "#3f3f3f";
  const luminance = (0.299 * r + 0.587 * g + 0.114 * b) / 255;
  return luminance > 0.6 ? "#3f3f3f" : "#ffffff";
}

function createClass(name) {
  return {
    id: createId("class"),
    name: name || "New Class",
    students: [],
  };
}

/**
 * Classroom Manager resta l'unica base per creare e modificare classi e
 * alunni. Le azioni di modifica qui in Teacher Registro non scrivono nulla:
 * portano l'utente su Classroom Manager, già sulla classe/azione giusta
 * grazie ai parametri nell'URL (letti da Classroom Manager stesso).
 */
function goToClassroomManager(classId, action) {
  const base = "https://paolafatigato.github.io/Class-Manager/";
  const params = new URLSearchParams();
  if (classId) params.set("classId", classId);
  if (action) params.set("action", action);
  const query = params.toString();
  window.open(query ? `${base}?${query}` : base, "_blank", "noopener");
}

/** Oggi come AAAA-MM-GG nel fuso locale (toISOString userebbe l'ora UTC). */
function todayLocalISO() {
  const d = new Date();
  const two = (n) => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${two(d.getMonth() + 1)}-${two(d.getDate())}`;
}

function createId(prefix) {
  return `${prefix}-${Math.random().toString(36).slice(2, 9)}`;
}

function getStudentAverage(student) {
  // Le verifiche archiviate (cambio anno scolastico / cambio quadrimestre)
  // non devono più contribuire alla media: si considerano solo quelle attive.
  const activeTests = state.tests.filter((test) => !test.archived);
  if (!activeTests.length) {
    return 0;
  }
  // Filtra i voti: esclude null, undefined e voti <= 2 (non svolti)
  // Se lo studente è facilitato, usa la versione facilitata di ogni test
  const scores = activeTests
    // getFinalScore usa già la versione che lo studente ha ricevuto per quella verifica
    .map((test) => getFinalScore(student, test))
    .filter((value) => value !== null && value !== undefined && value > 2);

  if (scores.length === 0) {
    return 0;
  }

  const sum = scores.reduce((total, value) => total + value, 0);
  return sum / scores.length;
}

// Le uniche chiavi che contano per l'undo: solo i dati di valutazione, MAI
// lo stato di navigazione (classe/verifica/vista selezionate) — undo deve
// riportare indietro i VOTI, non spostare la docente da un'altra parte.
function buildUndoSnapshot(dataToSave) {
  return JSON.stringify({
    tests: dataToSave.tests,
    settings: dataToSave.settings,
    studentScores: dataToSave.studentScores,
    studentTestVersions: dataToSave.studentTestVersions,
    studentFacilitated: dataToSave.studentFacilitated,
    studentPdp: dataToSave.studentPdp,
    studentChecks: dataToSave.studentChecks,
    studentParentConfig: dataToSave.studentParentConfig,
  });
}

function saveState() {
  // Salva preferenze UI e cache voti in localStorage (fallback offline)
  const knownMaps = buildKnownStudentMaps();
  const dataToSave = {
    tests: state.tests,
    settings: state.settings,
    selectedClassId: state.selectedClassId,
    selectedTestId: state.selectedTestId,
    selectedTestVersionId: state.selectedTestVersionId,
    selectedConfigVersionId: state.selectedConfigVersionId,
    view: state.view,
    studentScores: knownMaps.scores,
    studentTestVersions: knownMaps.testVersions,
    studentFacilitated: knownMaps.facilitated,
    studentPdp: knownMaps.pdp,
    studentChecks: knownMaps.checks,
    studentParentConfig: knownMaps.parentConfig,
  };

  // Registra lo stato COM'ERA prima di questa modifica, per Ctrl+Z. Non lo
  // facciamo mentre stiamo noi stessi applicando un undo/redo (altrimenti
  // si riempirebbe lo stack da solo), e solo se qualcosa è davvero cambiato.
  if (!isRestoringUndoSnapshot) {
    const currentSnapshot = buildUndoSnapshot(dataToSave);
    if (lastCommittedSnapshot !== null && currentSnapshot !== lastCommittedSnapshot) {
      undoStack.push(lastCommittedSnapshot);
      if (undoStack.length > UNDO_STACK_LIMIT) undoStack.shift();
      redoStack = [];
    }
    lastCommittedSnapshot = currentSnapshot;
  }

  localStorage.setItem(STORAGE_KEY, JSON.stringify(dataToSave));

  // Salva voti e test su Firebase con debounce (500ms)
  // così non spammiamo il DB a ogni tasto premuto
  scheduleGradingSave();
}

function scheduleGradingSave() {
  if (fbDb && fbUser && fbGradingLoaded) {
    clearTimeout(fbSaveTimer);
    fbSaveTimer = setTimeout(() => {
      fbSaveTimer = null;
      saveGradingToFirebase();
    }, 500);
  }
}

/** Invia subito le modifiche in attesa (es. quando l'app va in background sul telefono). */
function flushGradingSave() {
  if (!(fbDb && fbUser && fbGradingLoaded)) return;
  saveState(); // registra anche un valore digitato ma non ancora "confermato" con il blur
  clearTimeout(fbSaveTimer);
  fbSaveTimer = null;
  saveGradingToFirebase();
}

/** Riapplica uno snapshot (stringa JSON di buildUndoSnapshot) allo stato live. */
function applyUndoSnapshot(snapshotJson) {
  const data = JSON.parse(snapshotJson);

  state.tests = Array.isArray(data.tests) ? data.tests.map(normalizeTestFromFirebase) : [];
  state.tests.forEach((t) => { ensureTestVersions(t); ensureTestMeta(t); });
  state.settings = data.settings || state.settings;

  const scores = data.studentScores || {};
  const testVersions = data.studentTestVersions || {};
  const facilitated = data.studentFacilitated || {};
  const pdp = data.studentPdp || {};
  const checks = data.studentChecks || {};
  const parentConfig = data.studentParentConfig || {};

  state.classes.forEach((cls) => {
    cls.students.forEach((student) => {
      student.scores = scores[student.id] || {};
      student.testVersions = testVersions[student.id] || {};
      if (facilitated[student.id]) {
        student.facilitated = true;
      } else {
        delete student.facilitated;
      }
      student.checks = checks[student.id] || {};
      student.parentConfig = parentConfig[student.id] || {};
      if (pdp[student.id]) student.pdp = pdp[student.id]; else delete student.pdp;
    });
  });
}

function refreshAfterUndo() {
  renderConfig();
  renderTestTable();
  render();
}

/**
 * Se si sta scrivendo in una cella, registra prima quel valore come passo a sé:
 * così Ctrl+Z annulla proprio ciò che si è appena scritto (e non il passo
 * precedente), e il blur della cella non riscrive il vecchio valore dopo l'undo.
 */
function commitActiveGradeInput() {
  const el = document.activeElement;
  if (el && gradeTable.contains(el) && el.tagName === "INPUT") el.blur();
  saveState();
}

function performUndo() {
  commitActiveGradeInput();
  if (undoStack.length === 0) return;
  const target = undoStack.pop();
  redoStack.push(lastCommittedSnapshot);
  if (redoStack.length > UNDO_STACK_LIMIT) redoStack.shift();

  isRestoringUndoSnapshot = true;
  applyUndoSnapshot(target);
  lastCommittedSnapshot = target;
  saveState();
  isRestoringUndoSnapshot = false;

  refreshAfterUndo();
  setFirebaseStatus("↩️ Annullato");
}

function performRedo() {
  commitActiveGradeInput();
  if (redoStack.length === 0) return;
  const target = redoStack.pop();
  undoStack.push(lastCommittedSnapshot);
  if (undoStack.length > UNDO_STACK_LIMIT) undoStack.shift();

  isRestoringUndoSnapshot = true;
  applyUndoSnapshot(target);
  lastCommittedSnapshot = target;
  saveState();
  isRestoringUndoSnapshot = false;

  refreshAfterUndo();
  setFirebaseStatus("↪️ Ripristinato");
}

/**
 * Scrive su /users/{uid}/grading/ SOLO ciò che è cambiato da questo dispositivo
 * (aggiornamento per singolo campo, non sostituzione dell'intero nodo).
 * Così due dispositivi che modificano celle diverse non si cancellano a vicenda,
 * e un dispositivo con dati vecchi non può più sovrascrivere il lavoro degli altri.
 * Struttura:
 *   /grading/tests         → array delle verifiche (struttura, sezioni, pesi)
 *   /grading/scores        → { studentId: { testId: { sectionId: ... } } }
 *   /grading/facilitated   → { studentId: true }
 *   /grading/testVersions  → { studentId: { testId: versionId } }
 */
function saveGradingToFirebase() {
  if (!fbDb || !fbUser || !fbGradingLoaded || !fbBaseline) return;
  const previousBaseline = fbBaseline;
  const current = buildGradingPayload();
  const ops = diffGrading(previousBaseline, current);
  if (ops.length === 0) return;

  // Un solo percorso non valido non deve bloccare tutti i salvataggi: lo si salta.
  const updates = {};
  ops.forEach((op) => {
    const enc = encodeGradingOp(op);
    if (enc.path.some((seg) => typeof seg !== "string" && typeof seg !== "number" ? true : FB_ILLEGAL_KEY_CHARS.test(String(seg)) || String(seg) === "")) {
      console.warn("Salvataggio saltato (chiave non valida per Firebase):", enc.path);
      return;
    }
    updates[enc.path.join("/")] = enc.value === undefined ? null : enc.value;
  });
  if (Object.keys(updates).length === 0) return;

  // Da ora in avanti il cloud conterrà questo stato (le modifiche altrui
  // arriveranno dal listener e verranno unite, non sovrascritte).
  fbBaseline = current;
  fbPendingWrites++;
  const done = () => {
    fbPendingWrites = Math.max(0, fbPendingWrites - 1);
    if (fbPendingWrites === 0) persistBaseline();
  };
  try {
    fbDb.ref(`/users/${fbUser.uid}/grading`).update(updates)
      .then(() => {
        done();
        setFirebaseStatus("🟢 Voti sincronizzati su Firebase");
      })
      .catch((err) => {
        done();
        if (fbBaseline === current) fbBaseline = previousBaseline; // riproverà al prossimo salvataggio
        setFirebaseStatus(`❌ Errore salvataggio voti: ${err.message}`, "error");
      });
  } catch (err) {
    fbPendingWrites = Math.max(0, fbPendingWrites - 1);
    if (fbBaseline === current) fbBaseline = previousBaseline;
    setFirebaseStatus(`❌ Errore salvataggio voti: ${err.message}`, "error");
  }
}

// ── Chiavi studente: Firebase vieta . # $ / [ ] nelle chiavi ─────────
// Il nome completo dello studente è usato come chiave nelle mappe dei voti:
// se contiene uno di questi caratteri il salvataggio veniva rifiutato per intero
// e i voti restavano solo sul dispositivo (poi sovrascritti dal cloud).
const FB_ILLEGAL_KEY_CHARS = /[.#$/\[\]]/;
const FB_STUDENT_MAPS = ["scores", "testVersions", "facilitated", "checks", "parentConfig", "pdp"];
const FB_KEY_ESCAPES = { ".": "%2E", "#": "%23", "$": "%24", "/": "%2F", "[": "%5B", "]": "%5D" };

function encodeFbKey(key) {
  return String(key).replace(/[.#$/\[\]]/g, (c) => FB_KEY_ESCAPES[c]);
}

function decodeFbKey(key) {
  return String(key).replace(/%(2E|23|24|2F|5B|5D)/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
}

function mapObjectKeys(obj, fn) {
  const out = {};
  Object.keys(obj || {}).forEach((k) => { out[fn(k)] = obj[k]; });
  return out;
}

function encodeGradingOp(op) {
  if (!FB_STUDENT_MAPS.includes(op.path[0])) return op;
  if (op.path.length === 1) {
    return { ...op, value: isPlainObject(op.value) ? mapObjectKeys(op.value, encodeFbKey) : op.value };
  }
  const path = [...op.path];
  path[1] = encodeFbKey(path[1]);
  return { ...op, path };
}

// ── Backup locale prima di applicare dati dal cloud ─────────────────

const BACKUP_KEY = `${STORAGE_KEY}-local-backups`;
const BACKUP_LIMIT = 8;

function readBackups() {
  try {
    const list = JSON.parse(localStorage.getItem(BACKUP_KEY) || "[]");
    return Array.isArray(list) ? list : [];
  } catch (e) {
    return [];
  }
}

/** Conserva lo stato locale com'era PRIMA che il cloud lo sostituisca, così nulla va perso definitivamente. */
function backupLocalGrading(localPayload) {
  if (!localPayload || !localPayload.scores || Object.keys(localPayload.scores).length === 0) return;
  const list = readBackups();
  if (list.length && deepEqual(list[0].data, localPayload)) return;
  list.unshift({ at: Date.now(), data: localPayload });
  while (list.length > BACKUP_LIMIT) list.pop();
  try {
    localStorage.setItem(BACKUP_KEY, JSON.stringify(list));
  } catch (e) {
    list.length = Math.min(list.length, 2);
    try { localStorage.setItem(BACKUP_KEY, JSON.stringify(list)); } catch (e2) { /* spazio esaurito */ }
  }
}

function countScoreCells(payload) {
  let n = 0;
  const walk = (v) => {
    if (typeof v === "number") n++;
    else if (v && typeof v === "object") Object.values(v).forEach(walk);
  };
  walk(payload && payload.scores);
  return n;
}

function restoreLocalBackup() {
  const list = readBackups();
  if (list.length === 0) {
    alert("Nessun backup locale su questo dispositivo.");
    return;
  }
  const lines = list.map((b, i) =>
    `${i + 1}) ${new Date(b.at).toLocaleString("it-IT")} — ${countScoreCells(b.data)} voti`
  );
  const answer = prompt(`Backup disponibili su questo dispositivo:\n\n${lines.join("\n")}\n\nScrivi il numero da ripristinare (verrà risincronizzato su tutti i dispositivi):`, "1");
  const idx = parseInt(answer, 10) - 1;
  if (!(idx >= 0 && idx < list.length)) return;
  backupLocalGrading(buildGradingPayload());
  applyFirebaseGrading(list[idx].data);
  saveState();
  flushGradingSave();
  refreshAfterUndo();
  setFirebaseStatus("🛟 Backup ripristinato");
}

// ── Sincronizzazione voti: confronto per campo ──────────────────────

function isPlainObject(v) {
  return v !== null && typeof v === "object" && !Array.isArray(v);
}

function deepEqual(a, b) {
  if (a === b) return true;
  if (Array.isArray(a) || Array.isArray(b)) {
    if (!Array.isArray(a) || !Array.isArray(b) || a.length !== b.length) return false;
    return a.every((v, i) => deepEqual(v, b[i]));
  }
  if (isPlainObject(a) && isPlainObject(b)) {
    const keys = Object.keys(a);
    if (keys.length !== Object.keys(b).length) return false;
    return keys.every((k) => Object.prototype.hasOwnProperty.call(b, k) && deepEqual(a[k], b[k]));
  }
  return false;
}

/** Elimina null/undefined/NaN e contenitori vuoti: è ciò che Firebase non salva, così locale e cloud sono confrontabili. */
function pruneEmpty(v) {
  if (Array.isArray(v)) {
    const arr = v.map((x) => { const p = pruneEmpty(x); return p === undefined ? null : p; });
    return arr.some((x) => x !== null) ? arr : undefined;
  }
  if (isPlainObject(v)) {
    const out = {};
    Object.keys(v).forEach((k) => {
      const p = pruneEmpty(v[k]);
      if (p !== undefined) out[k] = p;
    });
    return Object.keys(out).length > 0 ? out : undefined;
  }
  if (v === null || v === undefined) return undefined;
  if (typeof v === "number" && !isFinite(v)) return undefined;
  return v;
}

function canonGrading(obj) {
  return pruneEmpty(JSON.parse(JSON.stringify(obj))) || {};
}

function firebaseToArray(v) {
  if (Array.isArray(v)) return v;
  if (v && typeof v === "object") return Object.values(v);
  return [];
}

/**
 * Mappe dei dati per studente. Gli studenti non presenti nelle classi caricate
 * (o classi non ancora caricate, es. subito dopo l'apertura) mantengono i voti già noti:
 * non vanno scambiati per voti cancellati, né nella cache locale né verso il cloud.
 */
function buildKnownStudentMaps() {
  const presentIds = new Set();
  state.classes.forEach((cls) => cls.students.forEach((s) => presentIds.add(s.id)));
  const withKnown = (known, built) => {
    const map = { ...(known || {}) };
    presentIds.forEach((id) => delete map[id]);
    return Object.assign(map, built);
  };
  return {
    scores: withKnown(state._studentScores, buildStudentScoresMap()),
    testVersions: withKnown(state._studentTestVersions, buildStudentTestVersionsMap()),
    facilitated: withKnown(state._studentFacilitated, buildStudentFacilitatedMap()),
    checks: withKnown(state._studentChecks, buildStudentChecksMap()),
    parentConfig: withKnown(state._studentParentConfig, buildStudentParentConfigMap()),
    pdp: withKnown(state._studentPdp, buildStudentPdpMap()),
  };
}

/** Stato locale dei voti nella stessa forma in cui sta su Firebase. */
function buildGradingPayload() {
  return canonGrading({
    tests: state.tests,
    archivedTests: state.archivedTests || [],
    settings: state.settings,
    ...buildKnownStudentMaps(),
  });
}

/** Dati ricevuti da Firebase nella stessa forma di buildGradingPayload(). */
function remoteToPayload(data) {
  const raw = JSON.parse(JSON.stringify(data || {}));
  const toTests = (v) => firebaseToArray(v).filter(Boolean).map(normalizeTestFromFirebase);
  return canonGrading({
    tests: toTests(raw.tests),
    archivedTests: toTests(raw.archivedTests),
    settings: raw.settings,
    scores: mapObjectKeys(raw.scores, decodeFbKey),
    testVersions: mapObjectKeys(raw.testVersions, decodeFbKey),
    facilitated: mapObjectKeys(raw.facilitated, decodeFbKey),
    checks: mapObjectKeys(raw.checks, decodeFbKey),
    parentConfig: mapObjectKeys(raw.parentConfig, decodeFbKey),
    pdp: mapObjectKeys(raw.pdp, decodeFbKey),
  });
}

const GRADING_TEST_ARRAYS = ["tests", "archivedTests"];

function diffGradingValues(a, b, path, out, guard) {
  if (deepEqual(a, b)) return;
  if (isPlainObject(a) && isPlainObject(b)) {
    new Set([...Object.keys(a), ...Object.keys(b)]).forEach((k) => {
      diffGradingValues(a[k], b[k], [...path, k], out, guard);
    });
    return;
  }
  out.push({ path, value: b, guard });
}

function sameIdSequence(a, b) {
  return a.length === b.length && a.every((el, i) => el && b[i] && el.id !== undefined && el.id === b[i].id);
}

/**
 * Elenco delle differenze { path, value } tra due stati. Un valore undefined = campo cancellato.
 * Per le verifiche, se l'elenco è lo stesso (stessi id nello stesso ordine) si confronta
 * verifica per verifica; se ne sono state aggiunte/tolte/riordinate si riscrive l'intero elenco.
 */
function diffGrading(base, cur) {
  const out = [];
  new Set([...Object.keys(base), ...Object.keys(cur)]).forEach((key) => {
    const a = base[key];
    const b = cur[key];
    if (GRADING_TEST_ARRAYS.includes(key) && Array.isArray(a) && Array.isArray(b) && sameIdSequence(a, b)) {
      b.forEach((el, i) => diffGradingValues(a[i], el, [key, i], out, { arr: key, idx: i, id: el.id }));
    } else {
      diffGradingValues(a, b, [key], out);
    }
  });
  return out;
}

/** Riapplica modifiche locali non ancora inviate sopra lo stato più recente del cloud. */
function applyGradingOps(payload, ops) {
  const result = JSON.parse(JSON.stringify(payload));
  ops.forEach((op) => {
    if (op.guard) {
      const el = result[op.guard.arr] && result[op.guard.arr][op.guard.idx];
      // La verifica è stata tolta/spostata altrove nel frattempo: non ricreare un pezzo orfano
      if (!el || el.id !== op.guard.id) return;
    }
    let node = result;
    for (let i = 0; i < op.path.length - 1; i++) {
      const k = op.path[i];
      if (node[k] === null || typeof node[k] !== "object") node[k] = {};
      node = node[k];
    }
    const last = op.path[op.path.length - 1];
    if (op.value === undefined) delete node[last];
    else node[last] = JSON.parse(JSON.stringify(op.value));
  });
  return pruneEmpty(result) || {};
}

function baselineStorageKey() {
  return fbUser ? `${STORAGE_KEY}-cloud-baseline-${fbUser.uid}` : null;
}

/**
 * L'ultimo stato confermato dal cloud viene ricordato anche tra una sessione e l'altra:
 * se l'app viene chiusa/sospesa sul telefono prima che una modifica parta, alla riapertura
 * si capisce cosa è stato modificato qui e lo si invia invece di sovrascriverlo col cloud.
 */
function persistBaseline() {
  const key = baselineStorageKey();
  if (!key || !fbBaseline) return;
  try {
    localStorage.setItem(key, JSON.stringify(fbBaseline));
  } catch (e) { /* spazio esaurito: si perde solo il recupero tra sessioni */ }
}

function loadPersistedBaseline() {
  const key = baselineStorageKey();
  if (!key) return null;
  try {
    const raw = localStorage.getItem(key);
    return raw ? JSON.parse(raw) : null;
  } catch (e) {
    return null;
  }
}

/** True se l'utente sta scrivendo in un campo di testo: ricostruire la pagina ora gli farebbe perdere ciò che digita. */
function isTypingInTextField() {
  const el = document.activeElement;
  if (!el || el.classList.contains("score-input")) return false; // la tabella voti ripristina da sola il focus
  if (el.tagName === "TEXTAREA" || el.isContentEditable) return true;
  if (el.tagName !== "INPUT") return false;
  return !["checkbox", "radio", "button", "submit", "range", "color", "file"].includes(el.type);
}

function handleGradingSnapshot(snapshot) {
  const hasData = snapshot.exists();
  const remote = remoteToPayload(hasData ? snapshot.val() : {});
  const first = !fbGradingLoaded;
  const local = buildGradingPayload();

  // Stato di partenza rispetto al quale calcolare "cosa ho modificato io"
  let base = fbBaseline;
  if (first) {
    base = loadPersistedBaseline();
    // Cloud ancora senza verifiche: la cache locale è l'unica fonte, va inviata
    if (!hasData || (!base && !(remote.tests && remote.tests.length))) base = {};
  }
  // All'apertura la cache locale può essere incompleta (le classi non erano ancora
  // caricate): una mancanza non vale come cancellazione, vince il cloud.
  const pending = base
    ? diffGrading(base, local).filter((op) => !first || op.value !== undefined)
    : [];

  fbBaseline = remote;
  fbGradingLoaded = true;
  if (fbPendingWrites === 0) persistBaseline();

  if (!first && deepEqual(remote, local)) return; // niente di nuovo (es. eco di una nostra scrittura)
  if (hasData) {
    // Cloud + le mie modifiche non ancora inviate: nessuna delle due parti va persa
    const next = pending.length ? applyGradingOps(remote, pending) : remote;
    // Prima di sostituire lo stato locale, se perde qualcosa, ne resta una copia ripristinabile
    if (!deepEqual(next, local)) backupLocalGrading(local);
    applyFirebaseGrading(next);
  }
  if (pending.length) scheduleGradingSave();
}

function flushDeferredGradingSnapshot() {
  if (!fbDeferredSnapshot || isTypingInTextField()) return;
  const snapshot = fbDeferredSnapshot;
  fbDeferredSnapshot = null;
  handleGradingSnapshot(snapshot);
}

/** Costruisce una mappa { studentId: { testId: { sectionId: ... } } } */
function buildStudentScoresMap() {
  const map = {};
  state.classes.forEach((cls) => {
    cls.students.forEach((student) => {
      if (student.scores && Object.keys(student.scores).length > 0) {
        map[student.id] = student.scores;
      }
    });
  });
  return map;
}

/** Costruisce una mappa { studentId: { testId: versionId } } */
function buildStudentTestVersionsMap() {
  const map = {};
  state.classes.forEach((cls) => {
    cls.students.forEach((student) => {
      if (student.testVersions && Object.keys(student.testVersions).length > 0) {
        map[student.id] = student.testVersions;
      }
    });
  });
  return map;
}

/** Costruisce una mappa { studentId: true } per gli studenti DSA/104 */
function buildStudentFacilitatedMap() {
  const map = {};
  state.classes.forEach((cls) => {
    cls.students.forEach((student) => {
      if (student.facilitated === true) {
        map[student.id] = true;
      }
    });
  });
  return map;
}

/** Costruisce una mappa { studentId: { testId: { checked, note } } } per le spunte */
function buildStudentChecksMap() {
  const map = {};
  state.classes.forEach((cls) => {
    cls.students.forEach((student) => {
      if (student.checks && Object.keys(student.checks).length > 0) {
        map[student.id] = student.checks;
      }
    });
  });
  return map;
}

/** Codici PDP per studente: { studentId: "D7 D8 C6" } (solo per l'insegnante, vedi pdp.js) */
function buildStudentPdpMap() {
  const map = {};
  state.classes.forEach((cls) => {
    cls.students.forEach((student) => {
      if (typeof student.pdp === "string" && student.pdp.trim()) map[student.id] = student.pdp.trim();
    });
  });
  return map;
}

/** Costruisce una mappa { studentId: { testId: { sections, generalComment, published, publishedAt } } }
 *  con le impostazioni della vista Genitori (voto/indicatore/niente per sezione + commento). */
function buildStudentParentConfigMap() {
  const map = {};
  state.classes.forEach((cls) => {
    cls.students.forEach((student) => {
      if (student.parentConfig && Object.keys(student.parentConfig).length > 0) {
        map[student.id] = student.parentConfig;
      }
    });
  });
  return map;
}



function loadState() {
  const saved = localStorage.getItem(STORAGE_KEY);
  if (!saved) {
    return structuredClone(defaultData);
  }

  try {
    const parsed = JSON.parse(saved);

    // Supporto formato vecchio che aveva le classi dentro
    const classesFromOld = parsed.students
      ? [
          {
            id: createId("class"),
            name: "Class 1",
            students: parsed.students ?? [],
          },
        ]
      : null;

    const testsFromOld = parsed.sections
      ? [
          {
            id: createId("test"),
            title: parsed.title ?? "New Test",
            subject: parsed.subject ?? "",
            sections: parsed.sections ?? [],
          },
        ]
      : null;

    // Nel formato nuovo le classi sono vuote (arrivano da Firebase);
    // nel formato vecchio potrebbero essere presenti temporaneamente.
    const classes = parsed.classes ?? classesFromOld ?? [];
    const tests = (parsed.tests ?? testsFromOld ?? []).map(test => ({
      ...test,
      subject: typeof test.subject === 'string' ? test.subject : ""
    }));
    
    // Assicura che ogni test abbia due versioni (Standard e Facilitata)
    tests.forEach(test => ensureTestVersions(test));

    const selectedClassId = parsed.selectedClassId ?? classes[0]?.id ?? null;
    const selectedTestId = parsed.selectedTestId ?? tests[0]?.id ?? null;
    const selectedTestVersionId = parsed.selectedTestVersionId ?? null;
    const selectedConfigVersionId = parsed.selectedConfigVersionId ?? null;
    const view = parsed.view ?? "home";

    // Ripristina le mappe dei voti, versioni e flag DSA per studente
    const studentScores = parsed.studentScores ?? {};
    const studentTestVersions = parsed.studentTestVersions ?? {};
    const studentFacilitated = parsed.studentFacilitated ?? {};
    const studentChecks = parsed.studentChecks ?? {};
    const studentPdp = parsed.studentPdp ?? {};
    const studentParentConfig = parsed.studentParentConfig ?? {};

    // Applica i dati salvati agli studenti già presenti (formato vecchio)
    classes.forEach((cls) => {
      cls.students.forEach((student) => {
        if (!student.scores) student.scores = {};
        if (!student.testVersions) student.testVersions = {};
        if (!student.checks) student.checks = {};
        if (!student.parentConfig) student.parentConfig = {};
        if (studentScores[student.id]) {
          Object.assign(student.scores, studentScores[student.id]);
        }
        if (studentTestVersions[student.id]) {
          Object.assign(student.testVersions, studentTestVersions[student.id]);
        }
        if (studentChecks[student.id]) {
          Object.assign(student.checks, studentChecks[student.id]);
        }
        if (studentParentConfig[student.id]) {
          Object.assign(student.parentConfig, studentParentConfig[student.id]);
        }
        if (studentFacilitated[student.id]) {
          student.facilitated = true;
        }
        if (studentPdp[student.id]) student.pdp = studentPdp[student.id];
      });
    });

    const data = {
      classes,
      settings: {
        subjects:    Array.isArray(parsed.settings?.subjects)    ? parsed.settings.subjects    : [],
        categories:  Array.isArray(parsed.settings?.categories)  ? parsed.settings.categories  : [],
        subsectionCategories: Array.isArray(parsed.settings?.subsectionCategories) ? parsed.settings.subsectionCategories : [...DEFAULT_SUBSECTION_CATEGORIES],
        classColors: (parsed.settings?.classColors && typeof parsed.settings.classColors === 'object') ? parsed.settings.classColors : {},
      },
      tests,
      selectedClassId,
      selectedTestId,
      selectedTestVersionId,
      selectedConfigVersionId,
      view,
      // Teniamo le mappe in state così mergeFirebaseClasses può usarle
      _studentScores: studentScores,
      _studentTestVersions: studentTestVersions,
      _studentFacilitated: studentFacilitated,
      _studentChecks: studentChecks,
      _studentPdp: studentPdp,
      _studentParentConfig: studentParentConfig,
      archivedTests: Array.isArray(parsed.archivedTests) ? parsed.archivedTests : [],
    };

    tests.forEach((testItem) => {
      ensureTestVersions(testItem);
      ensureTestMeta(testItem);
    });

    if (tests[0]) {
      normalizeStudentScores(classes, tests[0]);
    }

    return data;
  } catch (error) {
    return structuredClone(defaultData);
  }
}

/** Sigla da un nome ("translate" -> "TR", "assigned job" -> "AJ"). */
function postitAbbr(name) {
  const words = String(name ?? "").trim().split(/[\s\-_/]+/).filter(Boolean);
  if (words.length === 0) return "?";
  if (words.length === 1) return words[0].slice(0, 2).toUpperCase();
  return words.slice(0, 3).map((w) => w[0]).join("").toUpperCase();
}

/** Stampa un quadrato (post-it 76x76 mm, 6 per foglio A4) per alunno con
 *  sigla sezione, voto e commento di ogni cella commentata. */
function printPostits() {
  const selectedClass = getSelectedClass();
  const test = getSelectedTest();
  if (!test || !selectedClass) return;
  ensureTestVersions(test);
  ensureVersionSelections();
  const version = getVersionById(test, state.selectedTestVersionId);
  const boxes = (selectedClass.students ?? []).flatMap((student) => {
    const lines = [];
    (version?.sections ?? []).forEach((section) => {
      const sc = student.scores?.[test.id]?.[section.id];
      const comments = sc?.comments ?? {};
      const secAbbr = postitAbbr(section.name);
      const direct = String(comments.direct ?? "").trim();
      if (direct) lines.push({ tag: secAbbr, grade: sc?.direct, text: direct });
      (section.subsections ?? []).forEach((sub) => {
        const c = String(comments[sub.id] ?? "").trim();
        if (!c) return;
        lines.push({
          tag: secAbbr + " " + postitAbbr(sub.name),
          grade: sc?.subsections?.[sub.id],
          text: c,
        });
      });
    });
    if (lines.length === 0) return [];
    const body = lines
      .map((l) => {
        const g = l.grade === null || l.grade === undefined || l.grade === "" ? "" : " " + escapeHtml(String(l.grade));
        return "<p><b>" + escapeHtml(l.tag) + g + "</b> " + escapeHtml(l.text) + "</p>";
      })
      .join("");
    return '<div class="postit-box"><div class="postit-name">' + escapeHtml(student.name) + "</div>" + body + "</div>";
  }).map((h) => h);
  if (boxes.length === 0) {
    alert("Nessun commento da stampare.");
    return;
  }
  const area = document.createElement("div");
  area.id = "postitPrintArea";
  area.innerHTML = boxes.join("");
  document.body.appendChild(area);
  document.body.classList.add("printing-postit");
  window.print();
}

function exportCSV() {
  const selectedClass = getSelectedClass();
  const selectedTest = getSelectedTest();
  const students = selectedClass?.students ?? [];
  if (!selectedTest) {
    return;
  }
  ensureTestVersions(selectedTest);
  ensureVersionSelections();
  const activeVersion = getVersionById(
    selectedTest,
    state.selectedTestVersionId
  );
  const headers = ["Student", "Versione"];

  (activeVersion?.sections ?? []).forEach((section) => {
    if (section.subsections.length > 0) {
      section.subsections.forEach((subsection) => {
        headers.push(`${section.name} - ${subsection.name}`);
      });
      headers.push(`${section.name} - Total`);
    } else {
      headers.push(section.name);
    }
  });

  headers.push("Final Grade");

  const rows = students.map((student) => {
    const versionId = getStudentVersionId(
      student,
      selectedTest.id,
      getDefaultVersion(selectedTest)?.id
    );
    const versionLabel = getVersionById(selectedTest, versionId)?.name || "";
    const row = [student.name, versionLabel];

    (activeVersion?.sections ?? []).forEach((section) => {
      if (section.subsections.length > 0) {
        section.subsections.forEach((subsection) => {
          const value =
            student.scores[selectedTest.id]?.[section.id]?.subsections?.[
              subsection.id
            ] ?? "";
          row.push(value);
        });
        row.push(getSectionScore(student, selectedTest, section));
      } else {
        const value =
          student.scores[selectedTest.id]?.[section.id]?.direct ?? "";
        row.push(value);
      }
    });

    row.push(formatScore(getFinalScore(student, selectedTest, activeVersion)));
    return row;
  });

  const csvContent = [headers, ...rows]
    .map((row) => row.map(escapeCsv).join(","))
    .join("\n");

  const blob = new Blob([csvContent], { type: "text/csv;charset=utf-8;" });
  const url = URL.createObjectURL(blob);
  const link = document.createElement("a");
  link.href = url;
  const classLabel = selectedClass?.name ? `-${selectedClass.name}` : "";
  link.download = `${(selectedTest.title || "grades").replace(/\s+/g, "-")}${classLabel.replace(/\s+/g, "-")}.csv`;
  document.body.appendChild(link);
  link.click();
  document.body.removeChild(link);
  URL.revokeObjectURL(url);
}

/** Parser CSV minimale: virgolette, a capo nelle celle, separatore "," o ";". */
function parseCsv(text) {
  const clean = text.replace(/^﻿/, "");
  const firstLine = clean.split(/\r?\n/, 1)[0];
  const delim = (firstLine.match(/;/g) || []).length > (firstLine.match(/,/g) || []).length ? ";" : ",";
  const rows = [];
  let row = [];
  let cell = "";
  let quoted = false;
  for (let i = 0; i < clean.length; i++) {
    const ch = clean[i];
    if (quoted) {
      if (ch === '"' && clean[i + 1] === '"') { cell += '"'; i++; }
      else if (ch === '"') quoted = false;
      else cell += ch;
    } else if (ch === '"') quoted = true;
    else if (ch === delim) { row.push(cell); cell = ""; }
    else if (ch === "\n" || ch === "\r") {
      if (ch === "\r" && clean[i + 1] === "\n") i++;
      row.push(cell); cell = "";
      rows.push(row); row = [];
    } else cell += ch;
  }
  if (cell !== "" || row.length) { row.push(cell); rows.push(row); }
  return rows.filter((r) => r.some((c) => c.trim() !== ""));
}

/**
 * Importa voti (e commenti) nella verifica/versione selezionata.
 * Colonne: "Student" + le stesse dell'export ("Sezione" oppure
 * "Sezione - Sottosezione"); per i commenti aggiungere "<colonna> - commento".
 * Le celle vuote non sovrascrivono nulla. Gli studenti si riconoscono dal nome
 * (anche con nome e cognome invertiti).
 */
function importGradesFromCSV(text) {
  const selectedClass = getSelectedClass();
  const selectedTest = getSelectedTest();
  if (!selectedClass || !selectedTest) return;
  ensureTestVersions(selectedTest);
  ensureVersionSelections();
  const version = getVersionById(selectedTest, state.selectedTestVersionId);
  const rows = parseCsv(text);
  if (rows.length < 2) { alert("File vuoto o senza righe di dati."); return; }

  const norm = (s) => String(s ?? "").trim().toLowerCase().replace(/\s+/g, " ");
  const tokens = (s) => norm(s).replace(/\./g, " ").split(" ").filter(Boolean);
  // Gli studenti sono salvati come "Nome C." (e id "Cognome Nome"): ogni parola
  // del registro deve corrispondere a una parola diversa del CSV, e una
  // semplice iniziale vale per qualsiasi parola che inizi con quella lettera.
  const matchesStudent = (student, csvName) => {
    const csvTokens = tokens(csvName);
    return [student.name, student.id].some((label) => {
      const used = new Set();
      const own = tokens(label);
      return own.length > 0 && own.every((tok) => {
        const i = csvTokens.findIndex((c, k) => !used.has(k) && (tok.length === 1 ? c.startsWith(tok) : c === tok));
        if (i < 0) return false;
        used.add(i);
        return true;
      });
    });
  };

  // Il CSV ha meno parole del registro (es. solo "Tarek" per "Tarek R."): ogni parola del CSV
  // deve essere una parola del nome dell'alunno (o la sua iniziale).
  const matchesFirstName = (student, csvName) => {
    const csvTokens = tokens(csvName);
    return csvTokens.length > 0 && [student.name, student.id].some((label) => {
      const own = tokens(label);
      return csvTokens.every((c) => own.some((tok) => (c.length === 1 ? tok.startsWith(c) : tok === c)));
    });
  };

  // Colonna -> elenco di destinazioni { section, sub }. Si accetta "Sezione - Sottosezione",
  // il solo nome della sottosezione o il solo nome della sezione (se è univoco).
  // Se più sottosezioni della stessa sezione hanno lo stesso nome, l'export produce
  // intestazioni identiche: in quel caso valgono per ordine (la 1ª colonna con quel
  // nome è la 1ª sottosezione con quel nome, e così via).
  const targets = {};
  const addTarget = (key, target, ordered) => {
    const k = norm(key);
    const entry = targets[k] || (targets[k] = { list: [], ordered: true });
    if (!ordered) entry.ordered = false;
    if (!entry.list.some((t) => t.section === target.section && t.sub === target.sub)) entry.list.push(target);
  };
  (version?.sections ?? []).forEach((section) => {
    if (section.subsections.length > 0) {
      section.subsections.forEach((sub) => {
        addTarget(`${section.name} - ${sub.name}`, { section, sub }, true);
        addTarget(sub.name, { section, sub }, false);
      });
      if (section.subsections.length === 1) addTarget(section.name, { section, sub: section.subsections[0] }, false);
    } else {
      addTarget(section.name, { section, sub: null }, false);
    }
  });

  const headers = rows[0].map(norm);
  const nameCol = headers.findIndex((h) => ["student", "studente", "alunno", "nome", "pupil"].includes(h));
  if (nameCol < 0) { alert('Manca la colonna "Student".'); return; }
  const cols = [];
  const unknown = [];
  const occurrences = {};
  headers.forEach((h, idx) => {
    if (idx === nameCol) return;
    if (!h || h === "versione" || h === "final grade" || /\s-\s(total|totale)$/.test(h)) return; // calcolati: non si importano
    const isComment = /\s-\s(commento|comment)$/.test(h);
    const base = isComment ? h.replace(/\s-\s(commento|comment)$/, "") : h;
    const entry = targets[base];
    const occ = occurrences[h] = (occurrences[h] ?? -1) + 1;
    let target = null;
    if (entry) {
      if (entry.list.length === 1) target = entry.list[0];
      else if (entry.ordered) target = entry.list[occ] ?? null;
    }
    if (target) cols.push({ idx, isComment, ...target });
    else unknown.push(rows[0][idx]);
  });

  let updatedStudents = 0;
  const notFound = [];
  const seenAmbiguous = {};
  rows.slice(1).forEach((r) => {
    const name = r[nameCol];
    let found = selectedClass.students.filter((s) => matchesStudent(s, name));
    // Solo il nome (senza cognome): vale se nella classe c'è un solo alunno con quel nome.
    // Se ce ne sono di più non si indovina: finisce tra i "non trovati" (serve il cognome).
    let firstNameOnly = false;
    if (!found.length) {
      found = selectedClass.students.filter((s) => matchesFirstName(s, name));
      firstNameOnly = found.length > 1;
    }
    let student = found.length === 1 ? found[0] : null;
    if (firstNameOnly) {
      notFound.push(`${name} (più alunni con questo nome: aggiungi l'iniziale del cognome)`);
      return;
    }
    if (found.length > 1) {
      // Compagni con lo stesso nome (es. due "Leonardo F."): si assegnano per ordine di riga
      const groupKey = found.map((s) => s.id).join("|");
      const n = seenAmbiguous[groupKey] = (seenAmbiguous[groupKey] ?? -1) + 1;
      student = found[n] ?? null;
    }
    if (!student) { if (norm(name)) notFound.push(found.length > 1 ? `${name} (ambiguo)` : name); return; }
    let touched = false;
    cols.forEach(({ idx, isComment, section, sub }) => {
      const raw = String(r[idx] ?? "").trim();
      if (raw === "") return;
      ensureScoreStore(student, selectedTest.id, section.id);
      const store = student.scores[selectedTest.id][section.id];
      const key = sub ? sub.id : "direct";
      if (isComment) {
        if (!store.comments) store.comments = {};
        store.comments[key] = raw;
        touched = true;
      } else {
        const value = parseNumber(raw.replace(",", "."));
        if (value === null) return;
        if (sub) store.subsections[sub.id] = value; else store.direct = value;
        touched = true;
      }
    });
    if (touched) updatedStudents++;
  });

  saveState();
  renderTestTable();
  let msg = `Importati i dati di ${updatedStudents} studenti.`;
  if (notFound.length) msg += `\nNon trovati nella classe: ${notFound.join(", ")}`;
  if (unknown.length) msg += `\nColonne ignorate: ${unknown.join(", ")}`;
  alert(msg);
}

function getSelectedClass() {
  if (!state.classes || state.classes.length === 0) {
    return null;
  }
  const selected = state.classes.find(
    (classItem) => classItem.id === state.selectedClassId
  );
  return selected ?? state.classes[0];
}

function getSelectedTest() {
  if (!state.tests || state.tests.length === 0) {
    return null;
  }
  const selected = state.tests.find(
    (testItem) => testItem.id === state.selectedTestId
  );
  return selected ?? state.tests[0];
}

function ensureClassState() {
  // Se Firebase è connesso e sta caricando, non creare classi vuote
  if (fbUser && (!state.classes || state.classes.length === 0)) {
    // Le classi arriveranno dal listener Firebase – non fare nulla
    return;
  }
  if (!state.classes || state.classes.length === 0) {
    state.classes = [createClass("Class 1")];
  }
  const hasSelected = state.classes.some(
    (classItem) => classItem.id === state.selectedClassId
  );
  if (!state.selectedClassId || !hasSelected) {
    state.selectedClassId = state.classes[0]?.id ?? null;
  }
  if (state.view === "test") alignSelectedClassToTest(state.selectedTestId);
}

function ensureTestState() {
  if (!state.tests || state.tests.length === 0) {
    state.tests = [createTest("Test 1")];
  }
  state.tests.forEach((test) => { ensureTestVersions(test); ensureTestMeta(test); });
  const hasSelected = state.tests.some(
    (testItem) => testItem.id === state.selectedTestId
  );
  if (!state.selectedTestId || !hasSelected) {
    state.selectedTestId = state.tests[0]?.id ?? null;
  }
  ensureVersionSelections();
}

function generateClassName() {
  const count = state.classes?.length ?? 0;
  return `Class ${count + 1}`;
}

function generateTestName() {
  const count = state.tests?.length ?? 0;
  return `Test ${count + 1}`;
}

function normalizeStudentScores(classes, test) {
  const sectionIds = (getDefaultVersion(test)?.sections ?? []).map(
    (section) => section.id
  );
  classes.forEach((classItem) => {
    classItem.students.forEach((student) => {
      if (!student.scores) {
        student.scores = {};
      }
      const hasTestScores = Boolean(student.scores[test.id]);
      const looksOld = Object.keys(student.scores).some((key) =>
        sectionIds.includes(key)
      );
      if (!hasTestScores && looksOld) {
        const oldScores = student.scores;
        student.scores = {};
        student.scores[test.id] = oldScores;
      }
    });
  });
}

function escapeCsv(value) {
  if (value === null || value === undefined) {
    return "";
  }
  const stringValue = String(value);
  if (stringValue.includes(",") || stringValue.includes("\n")) {
    return `"${stringValue.replace(/"/g, '""')}"`;
  }
  return stringValue;
}


// =====================================================================
//  FIREBASE INTEGRATION (Realtime Database)
//  Struttura DB: /users/{uid}/classes/[{id, name, students: {...}}]
// =====================================================================

function initFirebase() {
  try {
    fbApp = firebase.initializeApp(FIREBASE_CONFIG);
  } catch (e) {
    fbApp = firebase.app();
  }
  fbAuth = firebase.auth();
  fbDb = firebase.database();

  // Telefono: quando l'app va in background il timer di salvataggio può non
  // scattare mai. Si invia subito tutto ciò che è in attesa.
  document.addEventListener("visibilitychange", () => {
    if (document.visibilityState === "hidden") flushGradingSave();
  });
  window.addEventListener("pagehide", flushGradingSave);
  // Aggiornamenti remoti rimandati mentre si scriveva in un campo di testo
  document.addEventListener("focusout", () => setTimeout(flushDeferredGradingSnapshot, 150));
  const logoutBtn = document.getElementById("logoutBtn");
  const userInfo = document.getElementById("userInfo");
  const firebaseBadge = document.getElementById("firebaseBadge");

  fbAuth.onAuthStateChanged((user) => {
    const prevUser = fbUser; // salva utente precedente PRIMA di sovrascrivere
    fbUser = user;

    if (user) {
      if (loginBtn) loginBtn.style.display = "none";
      if (logoutBtn) logoutBtn.style.display = "";
      if (userInfo) {
        userInfo.style.display = "";
        userInfo.textContent = `👤 ${user.displayName || user.email}`;
      }
      if (firebaseBadge) firebaseBadge.style.display = "";
      setFirebaseStatus("🟢 Connesso — caricamento classi e voti…");
      startClassesListener();
    } else {
      if (loginBtn) loginBtn.style.display = "";
      if (logoutBtn) logoutBtn.style.display = "none";
      if (userInfo) userInfo.style.display = "none";
      if (firebaseBadge) firebaseBadge.style.display = "none";
      setFirebaseStatus("🔒 Accedi con Google per caricare le classi da Firebase");

      if (fbClassesUnsubscribe && prevUser) {
        fbDb.ref(`/users/${prevUser.uid}/classes`).off("value", fbClassesUnsubscribe);
        fbClassesUnsubscribe = null;
      }
      if (fbGradingUnsubscribe && prevUser) {
        fbDb.ref(`/users/${prevUser.uid}/grading`).off("value", fbGradingUnsubscribe);
        fbGradingUnsubscribe = null;
      }
      clearTimeout(fbSaveTimer);
      fbSaveTimer = null;
      fbGradingLoaded = false;
      fbBaseline = null;
      fbPendingWrites = 0;
      fbDeferredSnapshot = null;
      state.classes = [];
      state._fbGrading = null;
      render();
    }
  });
}

/**
 * Listener real-time su /users/{uid}/classes
 * La struttura in Firebase è un array (indici 0,1,2…) di oggetti:
 *   { id: "...", name: "1A", students: { key: { name: "...", ... } } }
 */
function startClassesListener() {
  if (!fbDb || !fbUser) return;

  // Listener 1: classi (read-only da classroomanager)
  const classesRef = fbDb.ref(`/users/${fbUser.uid}/classes`);
  fbClassesUnsubscribe = classesRef.on(
    "value",
    (snapshot) => {
      const data = snapshot.val();
      if (!data) {
        setFirebaseStatus("⚠️ Nessuna classe trovata nel database");
        state.classes = [];
        render();
        return;
      }
      mergeFirebaseClasses(data);
      render();
      setFirebaseStatus(`🟢 Connesso — ${state.classes.length} classi, voti sincronizzati`);
    },
    (error) => {
      console.error("Firebase classes error:", error);
      setFirebaseStatus(`❌ ${error.message} — controlla le regole del Realtime Database`, "error");
    }
  );

  // Listener 2: voti/test (read-write, nostro grading app)
  const gradingRef = fbDb.ref(`/users/${fbUser.uid}/grading`);
  fbGradingUnsubscribe = gradingRef.on(
    "value",
    (snapshot) => {
      // Si sta scrivendo in un campo di testo: l'aggiornamento remoto viene
      // applicato appena si esce dal campo, per non cancellare ciò che si digita.
      if (fbGradingLoaded && isTypingInTextField()) {
        fbDeferredSnapshot = snapshot;
        return;
      }
      fbDeferredSnapshot = null;
      handleGradingSnapshot(snapshot);
    },
    (error) => {
      console.error("Firebase grading error:", error);
      setFirebaseStatus(`❌ Voti non sincronizzati: ${error.message}`, "error");
    }
  );
}

/**
 * Firebase converte array vuoti ([]) in null e array in oggetti con chiavi numeriche.
 * Questa funzione ripristina la struttura corretta di un test dopo il caricamento.
 */
function normalizeTestFromFirebase(test) {
  if (!test || typeof test !== 'object') return test;

  // Normalizza sections: Firebase può restituire un oggetto {"0":{...}} invece di array
  if (test.sections && !Array.isArray(test.sections)) {
    test.sections = Object.values(test.sections);
  }
  if (!Array.isArray(test.sections)) test.sections = [];
  test.sections.forEach((sec) => {
    // subsections: [] viene salvato come null da Firebase — ripristina a []
    if (sec.subsections && !Array.isArray(sec.subsections)) {
      sec.subsections = Object.values(sec.subsections);
    }
    if (!Array.isArray(sec.subsections)) sec.subsections = [];
  });

  // Normalizza versions
  if (test.versions && !Array.isArray(test.versions)) {
    test.versions = Object.values(test.versions);
  }
  if (!Array.isArray(test.versions)) test.versions = [];
  test.versions.forEach((ver) => {
    if (ver.sections && !Array.isArray(ver.sections)) {
      ver.sections = Object.values(ver.sections);
    }
    if (!Array.isArray(ver.sections)) ver.sections = [];
    ver.sections.forEach((sec) => {
      if (sec.subsections && !Array.isArray(sec.subsections)) {
        sec.subsections = Object.values(sec.subsections);
      }
      if (!Array.isArray(sec.subsections)) sec.subsections = [];
    });
  });

  return test;
}

/**
 * Applica allo state i dati di grading (cloud, già uniti alle modifiche locali in attesa).
 * `data` ha la forma di remoteToPayload()/buildGradingPayload().
 */
function applyFirebaseGrading(payload) {
  // Copia: state non deve condividere oggetti con fbBaseline, altrimenti le
  // modifiche locali si confonderebbero con lo stato "già sul cloud".
  const data = JSON.parse(JSON.stringify(payload));

  state.tests = firebaseToArray(data.tests).filter(Boolean).map(normalizeTestFromFirebase);
  state.tests.forEach((t) => { ensureTestVersions(t); ensureTestMeta(t); });

  // Verifiche archiviate (a inizio anno nuovo, da Classroom Manager): usabili
  // come modello per ricreare rapidamente una nuova verifica.
  state.archivedTests = firebaseToArray(data.archivedTests).filter(Boolean).map(normalizeTestFromFirebase);

  state.settings = normalizeSettings(data.settings);

  state._gradingFromFirebase = true; // da ora i test sono quelli veri di Firebase
  // Memorizza le mappe in state così mergeFirebaseClasses le userà
  state._studentScores = data.scores || {};
  state._studentTestVersions = data.testVersions || {};
  state._studentFacilitated = data.facilitated || {};
  state._studentChecks = data.checks || {};
  state._studentPdp = data.pdp || {};
  state._studentParentConfig = data.parentConfig || {};

  // Applica subito agli studenti già caricati
  state.classes.forEach((cls) => {
    cls.students.forEach((student) => {
      // Sostituzione completa (anche con {}): un voto cancellato su un altro
      // dispositivo deve sparire anche qui, non restare come valore vecchio.
      student.scores = state._studentScores[student.id] || {};
      student.testVersions = state._studentTestVersions[student.id] || {};
      student.checks = state._studentChecks[student.id] || {};
      student.parentConfig = state._studentParentConfig[student.id] || {};
      student.facilitated = state._studentFacilitated[student.id] === true;
      if (state._studentPdp[student.id]) student.pdp = state._studentPdp[student.id]; else delete student.pdp;
    });
  });

  migrateLegacyFacilitated();
  render();
}

/**
 * Converte i dati da Firebase al formato interno, preservando i voti locali.
 *
 * Firebase restituisce gli array come oggetti { "0": {...}, "1": {...} }
 * Ogni classe ha: { id, name, students: { key: { name, ... } } }
 * Ogni studente ha i campi "fullName" (usato come ID stabile) e "displayName" (visualizzato)
 */
function mergeFirebaseClasses(fbData) {
  // Stato attuale (voti già noti + modifiche locali non ancora inviate): le
  // classi vengono ricostruite da qui, così un cambio in Classroom Manager
  // non fa perdere ciò che si sta scrivendo.
  const knownGrading = buildGradingPayload();
  const studentScores = knownGrading.scores || {};
  const studentTestVersions = knownGrading.testVersions || {};
  const studentFacilitated = knownGrading.facilitated || {};
  const studentChecks = knownGrading.checks || {};
  const studentParentConfig = knownGrading.parentConfig || {};
  const studentPdp = knownGrading.pdp || {};

  // Firebase converte gli array JS in oggetti { "0": {...}, "1": {...} }
  const rawClasses = Array.isArray(fbData) ? fbData : Object.values(fbData);

  const cmColors = {}; // colori delle classi impostati in Classroom Manager
  const newClasses = rawClasses
    .filter(Boolean)
    .map((classData) => {
      // L'id della CLASSE è numerico (timestamp), usalo come stringa
      const classId = String(classData.id || createId("class"));
      const className = classData.name || classId;
      // Colore scelto in Classroom Manager per questa classe (se presente)
      const cmColor = normalizeHexColor(classData.color ?? classData.colore ?? classData.classColor);
      if (cmColor) cmColors[classId] = cmColor;

      // Gli studenti in classroomanager sono un array di { fullName, displayName }
      // senza campo "id" — Firebase li converte in oggetto con chiavi "0","1","2"...
      const studentsRaw = classData.students || {};
      const studentsArray = Array.isArray(studentsRaw)
        ? studentsRaw
        : Object.values(studentsRaw);

      const students = studentsArray
        .filter(Boolean)
        .map((studentData) => {
          // ⚠️ Gli studenti NON hanno un campo "id" in classroomanager.
          // Usiamo fullName (es. "Rossi Mario") come ID stabile — non cambia mai.
          const studentId = studentData[FB_STUDENT_FULLNAME_FIELD]
            || studentData.fullName
            || studentData.name
            || String(Math.random()); // ultimo fallback (non dovrebbe mai capitare)

          // Nome visualizzato nella tabella voti
          const studentName = studentData[FB_STUDENT_DISPLAY_FIELD]
            || studentData.displayName
            || studentId;

          return {
            id: studentId,           // "Rossi Mario" — stabile tra sessioni
            name: studentName,       // "Mario R."    — visualizzato
            scores: studentScores[studentId] || {},
            testVersions: studentTestVersions[studentId] || {},
            facilitated: studentFacilitated[studentId] === true,
            checks: studentChecks[studentId] || {},
            parentConfig: studentParentConfig[studentId] || {},
            ...(studentPdp[studentId] ? { pdp: studentPdp[studentId] } : {}),
          };
        });

      // Ordina per cognome (il fullName inizia con il cognome)
      students.sort((a, b) => a.id.localeCompare(b.id, "it"));

      return { id: classId, name: className, students };
    });

  newClasses.sort((a, b) => a.name.localeCompare(b.name, "it"));
  state.classes = newClasses;
  state._studentScores = studentScores;
  state._studentTestVersions = studentTestVersions;
  state._studentFacilitated = studentFacilitated;
  state._studentChecks = studentChecks;
  state._studentParentConfig = studentParentConfig;
  state._studentPdp = studentPdp;
  state._cmClassColors = cmColors;
  migrateLegacyFacilitated();

  const hasSelected = state.classes.some((c) => c.id === state.selectedClassId);
  if (!hasSelected && state.classes.length > 0) {
    state.selectedClassId = state.classes[0].id;
  }
  // Al reload sulla Valutazione: apri una classe che svolge davvero la verifica
  if (state.view === "test") alignSelectedClassToTest(state.selectedTestId);
}

function setFirebaseStatus(message, type = "info") {
  const el = document.getElementById("firebaseStatus");
  if (!el) return;
  el.textContent = message;
  el.style.color = type === "error" ? "#ffb3b3" : "rgba(255,255,255,0.85)";
}

// Le classi sono read-only da classroomanager — non scriviamo su Firebase
function saveClassesToFirebase() {}

// =====================================================================
//  VISTA GENITORI
//  Per ogni studente e per ogni sezione della verifica, l'insegnante
//  sceglie cosa vedrà il genitore: voto numerico, un indicatore
//  (🟢/🟡/🔴) oppure niente. Le modifiche si salvano da sole (bozza),
//  ma il genitore vede i dati SOLO dopo aver premuto "Pubblica".
//
//  Percorsi Firebase usati in aggiunta a /users/{uid}/...:
//    /publishedGrades/{teacherUid}/{testId}/{studentId}   → snapshot pubblicato (letto dai genitori)
//    /parentAccounts/{parentUid}                          → { teacherUid, studentId, classId, email }
//    /parentAccountsByTeacher/{teacherUid}/{parentUid}     → stesso oggetto, indicizzato per l'insegnante
//  Le regole di sicurezza da aggiungere al Realtime Database sono
//  descritte in FIREBASE_SETUP.md.
// =====================================================================

// Le 3 scelte del docente per COME mostrare le sezioni ai genitori, e i 3 livelli
// dell'indicatore (PARENT_SECTIONS_MODES, PARENT_INDICATOR_LEVELS, ecc.) sono
// dichiarati in cima al file: essendo "const", devono esistere già la primissima
// volta che renderParentsView() viene chiamata durante l'avvio dell'app.

/** Calcola automaticamente il livello dell'indicatore (good/mid/bad) dal
 *  rapporto voto/massimo della sezione, in base alla sufficienza (60%). */
function computeIndicatorLevel(score, max) {
  const numericMax = Number(max) || 0;
  if (numericMax <= 0) return "mid";
  const ratio = (Number(score) || 0) / numericMax;
  if (ratio >= PARENT_INDICATOR_GOOD_RATIO) return "good";
  if (ratio >= PARENT_INDICATOR_MID_RATIO) return "mid";
  return "bad";
}

/** Il "default" per le sezioni è memorizzato sulla verifica stessa (si sincronizza
 *  già con state.tests) e vale come punto di partenza per tutta la classe. */
function getTestParentSectionsDefaultMode(test) {
  return (test && PARENT_SECTIONS_MODES[test.parentSectionsDefaultMode]) ? test.parentSectionsDefaultMode : "grade";
}

function setTestParentSectionsDefaultMode(test, mode) {
  if (!test) return;
  test.parentSectionsDefaultMode = mode;
  saveState();
}

/** Griglia di valutazione visibile ai genitori: è una scelta unica per TUTTA la
 *  verifica (o tutti gli studenti la vedono, o nessuno) — non è personalizzabile
 *  per singolo studente come invece lo è sectionsMode. Di default è spenta. */
function getTestParentsShowRubric(test) {
  return !!(test && test.parentsShowRubric);
}

function setTestParentsShowRubric(test, value) {
  if (!test) return;
  test.parentsShowRubric = !!value;
  saveState();
}

/** Applica la modalità scelta in alto a TUTTI gli studenti della classe per questa
 *  verifica (e la ricorda come default per eventuali nuovi studenti). Dopo
 *  l'applicazione, l'insegnante può comunque cambiare la scelta per un singolo alunno. */
function applyClassWideSectionsMode(selectedClass, selectedTest, mode) {
  if (!selectedClass || !selectedTest) return;
  setTestParentSectionsDefaultMode(selectedTest, mode);
  selectedClass.students.forEach((student) => {
    const cfg = ensureParentConfigStore(student, selectedTest.id);
    cfg.sectionsMode = mode;
  });
  saveState();
  renderParentsView();
}

/** Garantisce che lo studente abbia una configurazione "genitori" per questo test;
 *  la prima volta la pre-compila con i commenti già scritti in Valutazione
 *  (l'insegnante potrà comunque modificarli o cancellarli liberamente). */
function ensureParentConfigStore(student, testId) {
  if (!student.parentConfig) student.parentConfig = {};
  if (!student.parentConfig[testId]) {
    const test = state.tests.find((t) => t.id === testId);
    student.parentConfig[testId] = {
      sectionsMode: getTestParentSectionsDefaultMode(test),
      generalComment: buildAutoParentComment(student, testId),
      published: false,
      publishedAt: null,
    };
  }
  const cfg = student.parentConfig[testId];
  // Migrazione da una vecchia configurazione per-sezione: torna al default "grade"
  if (!cfg.sectionsMode) cfg.sectionsMode = "grade";
  if (typeof cfg.generalComment !== "string") cfg.generalComment = "";
  return cfg;
}

function getParentSectionsMode(student, testId) {
  return ensureParentConfigStore(student, testId).sectionsMode;
}

function setParentSectionsMode(student, testId, mode) {
  const cfg = ensureParentConfigStore(student, testId);
  cfg.sectionsMode = mode;
  saveState();
}

/** Raccoglie in un unico testo i commenti già inseriti in Valutazione per questo test,
 *  sezione per sezione (comprese le sottosezioni). Usato per pre-compilare/rigenerare
 *  il commento generale per i genitori. */
function collectSectionCommentsText(student, testId) {
  const test = state.tests.find((t) => t.id === testId);
  if (!test) return "";
  const version =
    getVersionById(test, getStudentVersionId(student, testId, getDefaultVersion(test)?.id)) ??
    getDefaultVersion(test);
  const lines = [];
  (version?.sections ?? []).forEach((section) => {
    const sectionScores = student.scores?.[testId]?.[section.id];
    if (!sectionScores?.comments) return;
    const directComment = sectionScores.comments.direct;
    if (directComment) lines.push(`${section.name}: ${directComment}`);
    (section.subsections ?? []).forEach((sub) => {
      const c = sectionScores.comments[sub.id];
      if (c) lines.push(`${section.name} — ${sub.name}: ${c}`);
    });
  });
  return lines.join("\n");
}

/** Per ogni sottosezione con un voto assegnato, recupera (se esiste) il giudizio
 *  scritto nella Griglia di valutazione per QUEL voto preciso — cioè la riga della
 *  griglia che corrisponde al punteggio ottenuto da questo studente. Usato per
 *  pre-compilare/rigenerare il commento generale per i genitori insieme ai
 *  commenti di Valutazione. */
function collectRubricJudgmentsText(student, testId) {
  const test = state.tests.find((t) => t.id === testId);
  if (!test) return "";
  const version =
    getVersionById(test, getStudentVersionId(student, testId, getDefaultVersion(test)?.id)) ??
    getDefaultVersion(test);
  const lines = [];
  (version?.sections ?? []).forEach((section) => {
    const sectionScores = student.scores?.[testId]?.[section.id];
    if (!sectionScores?.subsections) return;
    (section.subsections ?? []).forEach((sub) => {
      if (!sub.rubric || typeof sub.rubric !== "object") return;
      const rawScore = sectionScores.subsections[sub.id];
      const score = parseNumber(rawScore);
      if (score === null || score === undefined) return;
      const judgment = sub.rubric[score];
      if (judgment) lines.push(`${section.name} — ${sub.name}: ${judgment}`);
    });
  });
  return lines.join("\n");
}

/** Unisce i commenti di sezione/sottosezione (Valutazione) e i giudizi della
 *  Griglia di valutazione corrispondenti al voto di questo studente in un unico
 *  testo: è il contenuto usato per pre-compilare/rigenerare il commento generale
 *  per i genitori. */
function buildAutoParentComment(student, testId) {
  const commentsText = collectSectionCommentsText(student, testId);
  const rubricText = collectRubricJudgmentsText(student, testId);
  return [commentsText, rubricText].filter(Boolean).join("\n");
}

/** Costruisce l'INTERA Griglia di valutazione da pubblicare per i genitori:
 *  stessa tabella che vede il docente (tutte le sezioni, tutte le
 *  sottosezioni, tutti i voti possibili da 0 al massimo), ma già "cotta"
 *  in dati semplici — sola lettura, senza formule né riferimenti allo
 *  stato interno. Per ogni sottosezione include anche il voto ottenuto
 *  da QUESTO studente, così il genitore può vedere quale riga corrisponde
 *  al proprio figlio. I giudizi mai scritti dal docente restano assenti
 *  dalla mappa (celle vuote, mai un placeholder). Usata solo quando il
 *  docente ha attivato "Griglia visibile ai genitori" per la verifica
 *  corrente. Torna null se non c'è nessuna colonna con un massimo > 0. */
function buildParentRubricGrid(student, test, version) {
  const sections = version?.sections ?? [];
  if (sections.length === 0) return null;

  let globalMaxRow = 0;
  sections.forEach((section) => {
    const fallbackPerSub = getSectionTotals(section).fallbackPerSubMax;
    (section.subsections ?? []).forEach((sub) => {
      const max = getSubsectionMax(section, sub, fallbackPerSub) ?? 0;
      globalMaxRow = Math.max(globalMaxRow, Math.ceil(max));
    });
  });
  if (globalMaxRow <= 0) return null;

  const outSections = sections
    .filter((section) => (section.subsections ?? []).length > 0)
    .map((section) => {
      const fallbackPerSub = getSectionTotals(section).fallbackPerSubMax;
      const sectionScores = student.scores?.[test.id]?.[section.id];
      const outSubsections = (section.subsections ?? []).map((sub) => {
        const max = getSubsectionMax(section, sub, fallbackPerSub) ?? 0;
        const rawScore = sectionScores?.subsections?.[sub.id];
        const studentScore = parseNumber(rawScore);
        const judgments = {};
        if (sub.rubric && typeof sub.rubric === "object") {
          Object.entries(sub.rubric).forEach(([rowScore, text]) => {
            if (text && String(text).trim()) judgments[rowScore] = text;
          });
        }
        return {
          name: sub.name || "Sub",
          max: formatScore(max),
          studentScore: (studentScore === null || studentScore === undefined) ? null : studentScore,
          judgments,
        };
      });
      return { name: section.name || "Sezione", subsections: outSubsections };
    });

  if (outSections.length === 0) return null;
  return { maxRow: globalMaxRow, sections: outSections };
}

function formatPublishDate(timestamp) {
  if (!timestamp) return "";
  try {
    return new Date(timestamp).toLocaleString("it-IT", {
      day: "2-digit", month: "2-digit", hour: "2-digit", minute: "2-digit",
    });
  } catch (e) {
    return "";
  }
}

function renderParentsView() {
  if (!parentsList) return;

  const selectedClass = getSelectedClass();
  const selectedTest = getSelectedTest();

  if (parentsClassSelect) {
    parentsClassSelect.innerHTML = "";
    state.classes.forEach((classItem) => {
      const option = document.createElement("option");
      option.value = classItem.id;
      option.textContent = classItem.name || "Classe";
      if (classItem.id === state.selectedClassId) option.selected = true;
      parentsClassSelect.appendChild(option);
    });
  }

  if (parentsTestSelect) {
    parentsTestSelect.innerHTML = "";
    state.tests
      .filter((test) => !test.archived)
      .forEach((test) => {
        const option = document.createElement("option");
        option.value = test.id;
        option.textContent = test.title || "Verifica";
        if (test.id === state.selectedTestId) option.selected = true;
        parentsTestSelect.appendChild(option);
      });
  }

  parentsList.innerHTML = "";
  // schede.js è caricato dopo questo file
  if (typeof renderSchedeBar === "function") renderSchedeBar(selectedClass, selectedTest);

  if (!selectedTest || !selectedClass) {
    if (parentsVersionSelect) parentsVersionSelect.innerHTML = "";
    if (parentsPublishStatus) parentsPublishStatus.textContent = "";
    if (parentsClassDefaultSelect) parentsClassDefaultSelect.innerHTML = "";
    if (parentsClassDefaultStatus) parentsClassDefaultStatus.textContent = "";
    return;
  }

  ensureTestVersions(selectedTest);
  ensureVersionSelections();

  if (parentsVersionSelect) {
    parentsVersionSelect.innerHTML = "";
    selectedTest.versions.forEach((version) => {
      const option = document.createElement("option");
      option.value = version.id;
      option.textContent = version.name || "Versione";
      if (version.id === state.selectedTestVersionId) option.selected = true;
      parentsVersionSelect.appendChild(option);
    });
  }

  const defaultVersion = getDefaultVersion(selectedTest);
  const students = selectedClass.students ?? [];
  const facilitatedVersionId = getFacilitatedVersionId(selectedTest);

  if (parentsClassDefaultSelect) {
    const testDefaultMode = getTestParentSectionsDefaultMode(selectedTest);
    parentsClassDefaultSelect.innerHTML = "";
    PARENT_SECTIONS_MODE_ORDER.forEach((modeKey) => {
      const opt = document.createElement("option");
      opt.value = modeKey;
      opt.textContent = PARENT_SECTIONS_MODES[modeKey].label;
      parentsClassDefaultSelect.appendChild(opt);
    });
    parentsClassDefaultSelect.value = testDefaultMode;
    parentsClassDefaultSelect.className = "parent-mode-select mode-" + testDefaultMode;
  }
  if (parentsClassDefaultStatus) {
    parentsClassDefaultStatus.textContent = students.length
      ? `si applica subito a tutti e ${students.length} gli studenti di ${selectedClass.name}`
      : "";
  }
  if (parentsRubricToggleBtn) {
    const rubricOn = getTestParentsShowRubric(selectedTest);
    parentsRubricToggleBtn.textContent = rubricOn
      ? "📐 Griglia visibile ai genitori: Sì"
      : "📐 Griglia visibile ai genitori: No";
    parentsRubricToggleBtn.classList.toggle("is-on", rubricOn);
    parentsRubricToggleBtn.title = rubricOn
      ? "I genitori vedono, per ogni voce, il giudizio della griglia corrispondente al voto dello studente. Clicca per nascondere a tutti."
      : "I genitori non vedono la griglia di valutazione. Clicca per mostrarla a tutti gli studenti della classe.";
  }

  // Scheda di ogni alunno: vedi schede.js
  if (typeof buildSchedaCard === "function") {
    students.forEach((student) => parentsList.appendChild(buildSchedaCard(student, selectedClass, selectedTest)));
    parentsList.querySelectorAll("textarea.scheda-card-edit").forEach(autoResizeRubricInput);
  }

  /* PUBBLICAZIONE DISATTIVATA PER ORA: vecchia scheda alunno
  students.forEach((student) => {
    const isFacilitated = isStudentFacilitated(student, selectedTest);
    const effectiveVersionId = isFacilitated && facilitatedVersionId
      ? facilitatedVersionId
      : getStudentVersionId(student, selectedTest.id, defaultVersion?.id);
    const version = getVersionById(selectedTest, effectiveVersionId) ?? defaultVersion;

    const cfg = ensureParentConfigStore(student, selectedTest.id);

    const card = document.createElement("div");
    card.className = "parent-student-card";
    if (cfg.published) card.classList.add("is-published");

    // — Intestazione —
    const head = document.createElement("div");
    head.className = "parent-student-head";
    const nameEl = document.createElement("span");
    nameEl.className = "parent-student-name";
    nameEl.textContent = student.name || "Studente";
    head.appendChild(nameEl);
    if (isFacilitated) {
      const badge = document.createElement("span");
      badge.className = "badge badge-facilitated";
      badge.textContent = "Facilitata";
      head.appendChild(badge);
    }
    const statusEl = document.createElement("span");
    statusEl.className = "parent-publish-badge" + (cfg.published ? " is-published" : "");
    statusEl.textContent = cfg.published
      ? `✅ Pubblicato il ${formatPublishDate(cfg.publishedAt)}`
      : "⚪ Non ancora pubblicato";
    head.appendChild(statusEl);

    const publishOneBtn = document.createElement("button");
    publishOneBtn.type = "button";
    publishOneBtn.className = "btn btn-secondary btn-small parent-publish-one-btn";
    publishOneBtn.textContent = cfg.published ? "📤 Ripubblica" : "📤 Pubblica";
    publishOneBtn.title = cfg.published
      ? `Aggiorna solo i dati di ${student.name || "questo alunno"} con le scelte attuali (voto, sezioni, commento)`
      : `Pubblica solo i dati di ${student.name || "questo alunno"}, senza toccare gli altri compagni`;
    publishOneBtn.addEventListener("click", () => publishParentForStudent(student, selectedClass, selectedTest));
    head.appendChild(publishOneBtn);

    card.appendChild(head);

    // — Voto finale: SEMPRE visibile —
    const finalWrap = document.createElement("div");
    finalWrap.className = "parent-teacher-final";
    const finalLabel = document.createElement("span");
    finalLabel.className = "parent-teacher-final-label";
    finalLabel.textContent = "Voto finale";
    const finalValue = document.createElement("span");
    finalValue.className = "parent-teacher-final-value";
    finalValue.textContent = `${formatScore(getFinalScore(student, selectedTest, version))} / 10`;
    finalWrap.appendChild(finalLabel);
    finalWrap.appendChild(finalValue);
    card.appendChild(finalWrap);

    // — Cosa vedrà il genitore per le sezioni: UNA scelta valida per tutte —
    const sectionsModeRow = document.createElement("div");
    sectionsModeRow.className = "parent-sections-mode-row";
    const sectionsModeLabel = document.createElement("span");
    sectionsModeLabel.className = "parent-sections-mode-label";
    sectionsModeLabel.textContent = "Il genitore vede, per le sezioni:";
    sectionsModeRow.appendChild(sectionsModeLabel);

    const modeSelect = document.createElement("select");
    const currentSectionsMode = getParentSectionsMode(student, selectedTest.id);
    modeSelect.className = "parent-mode-select mode-" + currentSectionsMode;
    PARENT_SECTIONS_MODE_ORDER.forEach((modeKey) => {
      const opt = document.createElement("option");
      opt.value = modeKey;
      opt.textContent = PARENT_SECTIONS_MODES[modeKey].label;
      modeSelect.appendChild(opt);
    });
    modeSelect.value = currentSectionsMode;
    modeSelect.addEventListener("change", (e) => {
      setParentSectionsMode(student, selectedTest.id, e.target.value);
      modeSelect.className = "parent-mode-select mode-" + e.target.value;
    });
    sectionsModeRow.appendChild(modeSelect);
    card.appendChild(sectionsModeRow);

    // — Voti di sezione: SEMPRE visibili al prof, in piccolo e a basso contrasto
    //   (indipendentemente da cosa vedrà il genitore) —
    const sections = version?.sections ?? [];
    if (sections.length > 0) {
      const hintList = document.createElement("div");
      hintList.className = "parent-teacher-section-hints";
      sections.forEach((section) => {
        const sectionScore = getSectionScore(student, selectedTest, section);
        const sectionMax = getSectionMax(section);
        const level = computeIndicatorLevel(sectionScore, sectionMax);
        const hint = document.createElement("span");
        hint.className = "parent-teacher-section-hint level-" + level;
        hint.textContent = `${section.name || "Sezione"}: ${formatScore(sectionScore)}/${formatScore(sectionMax)}`;
        hint.title = `Se mostrato come indicatore: ${PARENT_INDICATOR_LEVELS[level].label}`;
        hintList.appendChild(hint);
      });
      card.appendChild(hintList);
    }

    // — Commento generale: SEMPRE visibile —
    const commentWrap = document.createElement("div");
    commentWrap.className = "parent-comment-wrap";
    const commentLabel = document.createElement("label");
    commentLabel.textContent = "💬 Commento generale (visibile al genitore)";
    commentWrap.appendChild(commentLabel);
    const textarea = document.createElement("textarea");
    textarea.rows = 3;
    textarea.className = "parent-comment-textarea";
    textarea.placeholder = "Commento libero per la famiglia…";
    textarea.value = cfg.generalComment || "";
    textarea.addEventListener("change", (e) => {
      cfg.generalComment = e.target.value;
      saveState();
    });
    commentWrap.appendChild(textarea);

    // Il bottone "Rigenera" compare solo se esistono davvero commenti di sezione
    // e/o giudizi della griglia da recuperare
    const availableComments = buildAutoParentComment(student, selectedTest.id);
    if (availableComments) {
      const regenBtn = document.createElement("button");
      regenBtn.type = "button";
      regenBtn.className = "btn btn-secondary btn-small parent-regen-btn";
      regenBtn.textContent = "🔄 Rigenera da Valutazione e Griglia";
      regenBtn.title = "Sovrascrive il commento generale con i commenti di sezione/sottosezione di Valutazione e i giudizi della Griglia di valutazione corrispondenti al voto ottenuto";
      regenBtn.addEventListener("click", () => {
        cfg.generalComment = availableComments;
        textarea.value = availableComments;
        saveState();
      });
      commentWrap.appendChild(regenBtn);
    }
    card.appendChild(commentWrap);

    // NOTA: il bottone "Crea accesso genitore" per-alunno è stato sostituito
    // da un unico bottone generale (barra sopra l'elenco) che apre una
    // modale con tabella Alunno → Email con accesso. Vedi initParentsAccessManager().

    parentsList.appendChild(card);
  });
  */

  if (parentsPublishStatus) {
    parentsPublishStatus.textContent = students.length
      ? `${students.length} studenti · le scelte si salvano da sole, i genitori le vedono solo dopo "Pubblica"`
      : "Nessuno studente in questa classe.";
  }
}

/** Calcola lo snapshot "appiattito" (voto finale, sezioni secondo la
 *  modalità scelta, griglia se attiva, commento) da scrivere sotto
 *  /publishedGrades per UN alunno e UNA verifica. Usata sia dalla
 *  pubblicazione di tutta la classe sia da quella di un singolo alunno,
 *  così restano sempre coerenti tra loro. */
function computeParentSnapshotForStudent(student, selectedClass, selectedTest, defaultVersion, facilitatedVersionId, now) {
  const isFacilitated = isStudentFacilitated(student, selectedTest);
  const effectiveVersionId = isFacilitated && facilitatedVersionId
    ? facilitatedVersionId
    : getStudentVersionId(student, selectedTest.id, defaultVersion?.id);
  const version = getVersionById(selectedTest, effectiveVersionId) ?? defaultVersion;
  const cfg = ensureParentConfigStore(student, selectedTest.id);
  const sectionsMode = cfg.sectionsMode;

  // Se il genitore non deve vedere le sezioni, non pubblichiamo alcun dato di
  // sezione (non solo "nascosto in UI": proprio assente dallo snapshot).
  const sectionsOut = sectionsMode === "hidden"
    ? []
    : (version?.sections ?? []).map((section) => {
        const rawScore = getSectionScore(student, selectedTest, section);
        const rawMax = getSectionMax(section);
        if (sectionsMode === "grade") {
          return {
            name: section.name || "Sezione",
            mode: "grade",
            score: formatScore(rawScore),
            max: formatScore(rawMax),
          };
        }
        // sectionsMode === "indicator": il livello si autogenera dalla sufficienza,
        // non pubblichiamo il voto grezzo della sezione.
        return {
          name: section.name || "Sezione",
          mode: computeIndicatorLevel(rawScore, rawMax),
        };
      });

  // La Griglia di valutazione si pubblica solo se il docente l'ha attivata per
  // questa verifica E se le sezioni non sono nascoste al genitore (altrimenti
  // mostreremmo comunque un dettaglio di sezione che il docente ha scelto di
  // non condividere). Pubblichiamo l'INTERA griglia (tutte le righe, sola
  // lettura), non solo la riga del voto ottenuto: il genitore vede la stessa
  // tabella del docente, con evidenziato il voto del proprio figlio.
  const rubricOut = (getTestParentsShowRubric(selectedTest) && sectionsMode !== "hidden")
    ? buildParentRubricGrid(student, selectedTest, version)
    : null;

  return {
    testId: selectedTest.id,
    studentName: student.name || "",
    className: selectedClass.name || "",
    testTitle: selectedTest.title || "",
    subject: selectedTest.subject || "",
    finalScore: formatScore(getFinalScore(student, selectedTest, version)),
    // Bonus/malus della spunta incluso nel voto (null se non applicato)
    bonus: (getStudentCheckBonus(student, selectedTest) !== 0 && hasAnyScoreEntered(student, selectedTest, version))
      ? {
          value: getStudentCheckBonus(student, selectedTest),
          text: formatCheckBonus(getStudentCheckBonus(student, selectedTest)),
          label: selectedTest.checkboxLabel || "",
          note: student.checks?.[selectedTest.id]?.note || "",
        }
      : null,
    sections: sectionsOut,
    rubric: rubricOut,
    generalComment: cfg.generalComment || "",
    publishedAt: now,
  };
}

/** Pubblica lo stato attuale (voti/indicatori/commenti) per tutti gli studenti
 *  della classe selezionata, per la verifica selezionata. Scrive uno snapshot
 *  "appiattito" su /publishedGrades/{uid}/{testId}/{studentId}, che i genitori
 *  collegati possono leggere senza avere accesso al resto dei dati. */
function publishParentsForCurrentTest() {
  if (!fbDb || !fbUser) {
    alert("Devi essere connesso con Google per pubblicare i dati per i genitori.");
    return;
  }
  const selectedClass = getSelectedClass();
  const selectedTest = getSelectedTest();
  if (!selectedClass || !selectedTest) return;

  if (!confirm(`Pubblicare i dati di "${selectedTest.title}" per ${selectedClass.students.length} studenti della classe ${selectedClass.name}?\n\nI genitori collegati potranno vederli da subito.`)) {
    return;
  }

  const defaultVersion = getDefaultVersion(selectedTest);
  const facilitatedVersionId = getFacilitatedVersionId(selectedTest);
  const now = Date.now();
  const updates = {};

  selectedClass.students.forEach((student) => {
    const snapshot = computeParentSnapshotForStudent(student, selectedClass, selectedTest, defaultVersion, facilitatedVersionId, now);
    updates[`/publishedGrades/${fbUser.uid}/${student.id}/${selectedTest.id}`] = snapshot;
    const cfg = ensureParentConfigStore(student, selectedTest.id);
    cfg.published = true;
    cfg.publishedAt = now;
  });

  fbDb.ref().update(updates)
    .then(() => {
      saveState();
      renderParentsView();
      setFirebaseStatus("🟢 Dati pubblicati per i genitori");
    })
    .catch((err) => {
      alert("Errore durante la pubblicazione: " + err.message);
    });
}

/** Pubblica lo stato attuale SOLO per UN alunno, per la verifica
 *  selezionata — senza toccare gli altri compagni di classe. Utile per
 *  pubblicare man mano che finisci di correggere, invece di aspettare
 *  di aver corretto tutti prima di premere "Pubblica" in blocco. */
function publishParentForStudent(student, selectedClass, selectedTest) {
  if (!fbDb || !fbUser) {
    alert("Devi essere connesso con Google per pubblicare i dati per i genitori.");
    return;
  }
  if (!student || !selectedClass || !selectedTest) return;

  const defaultVersion = getDefaultVersion(selectedTest);
  const facilitatedVersionId = getFacilitatedVersionId(selectedTest);
  const now = Date.now();

  const snapshot = computeParentSnapshotForStudent(student, selectedClass, selectedTest, defaultVersion, facilitatedVersionId, now);
  const updates = {};
  updates[`/publishedGrades/${fbUser.uid}/${student.id}/${selectedTest.id}`] = snapshot;

  fbDb.ref().update(updates)
    .then(() => {
      const cfg = ensureParentConfigStore(student, selectedTest.id);
      cfg.published = true;
      cfg.publishedAt = now;
      saveState();
      renderParentsView();
      setFirebaseStatus(`🟢 Dati di ${student.name} pubblicati per i genitori`);
    })
    .catch((err) => {
      alert("Errore durante la pubblicazione: " + err.message);
    });
}


// ── Accessi genitori (email + password) ──────────────────────────────
// (parentAccountDialogContext è dichiarata in cima al file, prima di init())

function initParentAccountDialog() {
  const dialog = document.getElementById("parentAccountDialog");
  if (!dialog) return;
  const cancelBtn = document.getElementById("parentAccountCancelBtn");
  const createBtn = document.getElementById("parentAccountCreateBtn");
  const genPwBtn = document.getElementById("parentAccountGeneratePwBtn");

  cancelBtn?.addEventListener("click", () => dialog.close());
  genPwBtn?.addEventListener("click", () => {
    document.getElementById("parentAccountPasswordInput").value = generateRandomPassword();
  });
  createBtn?.addEventListener("click", () => {
    const email = document.getElementById("parentAccountEmailInput").value.trim();
    const errorEl = document.getElementById("parentAccountError");
    errorEl.style.display = "none";
    if (!email) {
      errorEl.textContent = "Inserisci un'email valida.";
      errorEl.style.display = "";
      return;
    }
    if (!parentAccountDialogContext) return;
    createBtn.disabled = true;
    createParentAccount(email, parentAccountDialogContext.student, parentAccountDialogContext.classItem)
      .then(({ password }) => {
        createBtn.disabled = false;
        dialog.close();
        alert(`Accesso creato per ${parentAccountDialogContext.student.name}.\n\nComunica alla famiglia:\nEmail: ${email}\nPassword: ${password}\nPagina: genitori.html`);
        renderParentsAccountsList();
      })
      .catch((err) => {
        createBtn.disabled = false;
        errorEl.textContent = "Errore: " + err.message;
        errorEl.style.display = "";
      });
  });
}

function generateRandomPassword() {
  const chars = "ABCDEFGHJKLMNPQRSTUVWXYZabcdefghijkmnpqrstuvwxyz23456789";
  let out = "";
  for (let i = 0; i < 10; i++) out += chars[Math.floor(Math.random() * chars.length)];
  return out;
}

function openParentAccountDialog(student, classItem) {
  parentAccountDialogContext = { student, classItem };
  document.getElementById("parentAccountStudentLabel").textContent =
    `Per: ${student.name} — classe ${classItem?.name || ""}`;
  document.getElementById("parentAccountEmailInput").value = "";
  document.getElementById("parentAccountPasswordInput").value = "";
  document.getElementById("parentAccountError").style.display = "none";
  document.getElementById("parentAccountDialog").showModal();
}

/** Suggerisce un alias "+" (Gmail e molti altri provider lo supportano):
 *  la posta arriva comunque nella casella reale, ma per Firebase è un
 *  indirizzo diverso — utile quando l'email voluta è già in uso (es.
 *  coincide con l'email Google dell'insegnante stessa). */
function emailAliasSuggestion(email) {
  const parts = String(email || "").split("@");
  if (parts.length !== 2 || !parts[0] || !parts[1]) return "nome+prova@dominio.it";
  return `${parts[0]}+prova@${parts[1]}`;
}

/** Converte un record /parentAccounts/{uid} nella forma { studentId: {...} },
 *  gestendo sia il formato attuale (students: {...}) sia quello "legacy"
 *  (un singolo studentId in cima al record, da prima di questo aggiornamento). */
function normalizeStudentsMap(link) {
  if (link && link.students && typeof link.students === "object") {
    return Object.assign({}, link.students);
  }
  if (link && link.studentId) {
    return {
      [link.studentId]: {
        studentId: link.studentId,
        studentName: link.studentName || "",
        classId: link.classId || "",
        className: link.className || "",
      },
    };
  }
  return {};
}

/** Collega un'email a uno studente. Se questo insegnante ha già creato un
 *  accesso con la stessa email (es. il fratello/la sorella), NON crea un
 *  secondo account Firebase (email univoca per forza) ma aggiunge lo
 *  studente all'accesso già esistente, riusando la stessa password.
 *  Altrimenti crea un nuovo account Firebase (email+password) usando una
 *  app Firebase "secondaria", così l'insegnante non viene sloggata dalla
 *  propria sessione. Risolve con { reused, password }. */
function createParentAccount(email, student, classItem) {
  if (!fbUser) return Promise.reject(new Error("Devi essere connesso come insegnante."));
  const emailNorm = email.trim().toLowerCase();
  if (!emailNorm) return Promise.reject(new Error("Inserisci un'email valida."));

  return fbDb.ref(`/parentAccountsByTeacher/${fbUser.uid}`).once("value")
    .then((snapshot) => {
      const data = snapshot.val() || {};
      const existingEntry = Object.entries(data)
        .find(([, link]) => (link?.email || "").trim().toLowerCase() === emailNorm);

      // ── Caso 1: l'email esiste già fra i TUOI accessi genitori: la
      //    riusiamo, aggiungendo solo il nuovo studente (fratelli/sorelle). ──
      if (existingEntry) {
        const [parentUid, existingLink] = existingEntry;
        const students = normalizeStudentsMap(existingLink);
        if (students[student.id]) {
          return Promise.reject(new Error(`"${email}" ha già accesso ai dati di ${student.name}.`));
        }
        students[student.id] = {
          studentId: student.id,
          studentName: student.name || "",
          classId: classItem?.id || "",
          className: classItem?.name || "",
        };
        const newLink = {
          teacherUid: fbUser.uid,
          email: existingLink.email,
          password: existingLink.password || "",
          createdAt: existingLink.createdAt || Date.now(),
          students,
        };
        const updates = {};
        updates[`/parentAccounts/${parentUid}`] = newLink;
        updates[`/parentAccountsByTeacher/${fbUser.uid}/${parentUid}`] = newLink;
        return fbDb.ref().update(updates).then(() => ({ reused: true, password: newLink.password }));
      }

      // ── Caso 2: email nuova per te: crea un account Firebase a parte. ──
      const password = generateRandomPassword();
      let secondaryApp;
      try {
        secondaryApp = firebase.app("Secondary");
      } catch (e) {
        secondaryApp = firebase.initializeApp(FIREBASE_CONFIG, "Secondary");
      }
      const secondaryAuth = secondaryApp.auth();

      return secondaryAuth.createUserWithEmailAndPassword(email, password)
        .then((cred) => {
          const parentUid = cred.user.uid;
          const newLink = {
            teacherUid: fbUser.uid,
            email,
            // Salvata in chiaro (solo qui) per poterla mostrare/copiare/inviare
            // di nuovo in un secondo momento: le regole del Realtime Database
            // limitano la lettura di questo nodo al solo insegnante proprietario
            // e al singolo genitore a cui appartiene, quindi non aumenta
            // l'esposizione rispetto a chi già la conosceva.
            password,
            createdAt: Date.now(),
            students: {
              [student.id]: {
                studentId: student.id,
                studentName: student.name || "",
                classId: classItem?.id || "",
                className: classItem?.name || "",
              },
            },
          };
          const updates = {};
          updates[`/parentAccounts/${parentUid}`] = newLink;
          updates[`/parentAccountsByTeacher/${fbUser.uid}/${parentUid}`] = newLink;
          return fbDb.ref().update(updates).finally(() => secondaryAuth.signOut());
        })
        .then(() => ({ reused: false, password }))
        .catch((err) => {
          if (err && err.code === "auth/email-already-in-use") {
            throw new Error(
              `"${email}" è già registrata su un altro account di questo sito (magari la tua email da insegnante, oppure un accesso creato per un'altra classe). ` +
              `Prova con un indirizzo leggermente diverso, ad es. un alias "+": ${emailAliasSuggestion(email)} — la posta arriva comunque nella stessa casella.`
            );
          }
          throw err;
        });
    });
}

/** Elenca gli accessi genitori già creati da questo insegnante (sola lettura). */
function renderParentsAccountsList() {
  if (!parentsAccountsList || !fbDb || !fbUser) return;
  fbDb.ref(`/parentAccountsByTeacher/${fbUser.uid}`).once("value")
    .then((snapshot) => {
      const data = snapshot.val();
      parentsAccountsList.innerHTML = "";
      if (!data) {
        parentsAccountsList.innerHTML = `<p class="settings-hint">Nessun accesso genitore creato finora.</p>`;
        return;
      }
      const rows = [];
      Object.values(data).forEach((link) => {
        const students = normalizeStudentsMap(link);
        Object.values(students).forEach((s) => {
          rows.push({ studentName: s.studentName, className: s.className, email: link.email });
        });
      });
      rows.sort((a, b) => (a.studentName || "").localeCompare(b.studentName || "", "it"));
      rows.forEach((row) => {
        const el = document.createElement("div");
        el.className = "parent-account-item";
        el.innerHTML =
          `<strong>${escapeHtml(row.studentName)}</strong> ` +
          `<span class="parent-account-class">${escapeHtml(row.className || "")}</span> — ` +
          `<span class="parent-account-email">${escapeHtml(row.email)}</span>`;
        parentsAccountsList.appendChild(el);
      });
    })
    .catch((err) => {
      parentsAccountsList.innerHTML =
        `<p class="settings-hint">Impossibile caricare gli accessi (${escapeHtml(err.message)}). Controlla le regole del Realtime Database — vedi FIREBASE_SETUP.md.</p>`;
    });
}

// ── Gestione accessi genitori: bottone generale + modale con tabella ────
// Sostituisce il vecchio bottone "🔑 Crea accesso genitore" per-alunno con
// un unico bottone sopra l'elenco della vista Genitori. La modale mostra,
// per la classe selezionata, una riga per alunno con le email che hanno
// già accesso ai suoi dati (colonna 2), più un piccolo form per
// aggiungerne altre (es. mamma e papà separatamente) o revocarle.
// (parentsAccessManagerDialog è dichiarata in cima al file, prima di init())

/** Crea (una sola volta) il bottone generale e la modale di gestione
 *  accessi, inserendo il bottone appena sopra l'elenco degli alunni
 *  della vista Genitori. */
function initParentsAccessManager() {
  if (document.getElementById("parentsAccessManagerBtn")) return; // già inizializzato
  if (!parentsList || !parentsList.parentNode) return;

  const bar = document.createElement("div");
  bar.className = "parents-access-manager-bar";

  const btn = document.createElement("button");
  btn.type = "button";
  btn.id = "parentsAccessManagerBtn";
  btn.className = "btn btn-secondary btn-small";
  btn.textContent = "🔑 Gestisci accessi genitori";
  btn.addEventListener("click", openParentsAccessManager);
  bar.appendChild(btn);

  const hint = document.createElement("span");
  hint.className = "parents-access-manager-hint";
  hint.textContent = "Un unico posto per vedere e gestire le email collegate a ogni alunno di questa classe.";
  bar.appendChild(hint);

  parentsList.parentNode.insertBefore(bar, parentsList);

  const dialog = document.createElement("dialog");
  dialog.id = "parentsAccessManagerDialog";
  dialog.innerHTML =
    `<div class="parents-access-dialog-inner">` +
      `<h3>🔑 Accessi genitori</h3>` +
      `<p class="settings-hint" id="parentsAccessManagerSubtitle"></p>` +
      `<p class="parents-access-toast" id="parentsAccessToast" style="display:none;"></p>` +
      `<div class="parents-access-table-wrap">` +
        `<table class="parents-access-table">` +
          `<thead><tr><th>Alunno</th><th>Email con accesso</th></tr></thead>` +
          `<tbody id="parentsAccessTableBody"></tbody>` +
        `</table>` +
      `</div>` +
      `<p class="parents-access-mail-hint">✉️ "Invia a tutti" apre una scheda Gmail già pronta (email + password) per ciascun genitore: dovrai comunque premere Invia una volta per ciascuna — un sito statico non può spedire email al posto tuo.</p>` +
      `<div class="parents-access-dialog-actions">` +
        `<button type="button" class="btn btn-secondary btn-small" id="parentsAccessSendAllBtn">✉️ Invia a tutti i genitori</button>` +
        `<button type="button" class="btn btn-secondary btn-small" id="parentsAccessManagerCloseBtn">Chiudi</button>` +
      `</div>` +
    `</div>`;
  document.body.appendChild(dialog);
  parentsAccessManagerDialog = dialog;

  dialog.querySelector("#parentsAccessManagerCloseBtn").addEventListener("click", () => dialog.close());
  dialog.querySelector("#parentsAccessSendAllBtn").addEventListener("click", sendAllParentsEmails);
  dialog.addEventListener("click", (event) => {
    if (event.target === dialog) dialog.close(); // click sullo sfondo
  });
}

function openParentsAccessManager() {
  const selectedClass = getSelectedClass();
  if (!selectedClass) {
    alert("Seleziona prima una classe.");
    return;
  }
  if (!fbDb || !fbUser) {
    alert("Devi essere connesso con Google per gestire gli accessi genitori.");
    return;
  }
  if (!parentsAccessManagerDialog) return;

  const subtitle = document.getElementById("parentsAccessManagerSubtitle");
  if (subtitle) {
    subtitle.textContent = `Classe ${selectedClass.name || ""} — aggiungi o rimuovi le email che possono vedere i voti di ciascun alunno.`;
  }
  parentsAccessManagerDialog.showModal();
  renderParentsAccessTable(selectedClass);
}

/** Ricarica dal database gli accessi già creati e ridisegna la tabella
 *  Alunno → Email per la classe passata. Tiene anche aggiornato
 *  parentsAccessCurrentAccounts, usato dal tasto "Invia a tutti". */
function renderParentsAccessTable(classItem) {
  const tbody = document.getElementById("parentsAccessTableBody");
  if (!tbody) return;
  tbody.innerHTML = `<tr><td colspan="2" class="parents-access-loading">Caricamento…</td></tr>`;

  fbDb.ref(`/parentAccountsByTeacher/${fbUser.uid}`).once("value")
    .then((snapshot) => {
      const data = snapshot.val() || {};
      const byStudent = {};
      Object.entries(data).forEach(([parentUid, link]) => {
        if (!link) return;
        const linkedStudents = normalizeStudentsMap(link);
        Object.keys(linkedStudents).forEach((studentId) => {
          if (!byStudent[studentId]) byStudent[studentId] = [];
          byStudent[studentId].push({
            parentUid,
            email: link.email || "",
            password: link.password || "", // assente per gli accessi creati prima di questo aggiornamento
          });
        });
      });

      tbody.innerHTML = "";
      parentsAccessCurrentAccounts = [];
      const students = (classItem.students || []).slice()
        .sort((a, b) => (a.name || "").localeCompare(b.name || "", "it"));

      if (students.length === 0) {
        tbody.innerHTML = `<tr><td colspan="2" class="parents-access-loading">Nessuno studente in questa classe.</td></tr>`;
        return;
      }

      students.forEach((student) => {
        const accounts = (byStudent[student.id] || []).sort((a, b) => a.email.localeCompare(b.email, "it"));
        accounts.forEach((acc) => {
          if (acc.password) {
            parentsAccessCurrentAccounts.push({ email: acc.email, password: acc.password, studentName: student.name || "" });
          }
        });
        tbody.appendChild(buildParentsAccessRow(student, classItem, accounts));
      });
    })
    .catch((err) => {
      tbody.innerHTML = `<tr><td colspan="2" class="parents-access-loading">Impossibile caricare gli accessi (${escapeHtml(err.message)}).</td></tr>`;
    });
}

/** Costruisce il link per aprire una bozza già pronta (destinatario,
 *  oggetto, corpo con link al portale e credenziali) per un singolo
 *  genitore. Usa il "compose" web di Gmail invece di mailto:, perché
 *  mailto: chiede al sistema operativo quale app di posta usare — e se
 *  usi Gmail da browser (senza un client di posta installato), Gmail
 *  spesso non compare nemmeno tra le opzioni. Il link Gmail apre invece
 *  direttamente una nuova scheda del browser, già pronta per l'invio. */
function buildParentMailto(email, password, studentName) {
  const subject = `Accesso al Registro voti di ${studentName}`;
  const body =
`Ciao,

da qui puoi consultare i voti di ${studentName}:
${PARENT_PORTAL_URL}

Email di accesso: ${email}
Password: ${password}

Un saluto.`;
  return `https://mail.google.com/mail/?view=cm&fs=1&to=${encodeURIComponent(email)}&su=${encodeURIComponent(subject)}&body=${encodeURIComponent(body)}`;
}

/** Apre una bozza pre-compilata su Gmail per OGNI genitore con password
 *  salvata nella classe corrente, una scheda del browser per volta.
 *  L'invio vero e proprio resta manuale: un sito statico non può
 *  spedire email al posto tuo. */
function sendAllParentsEmails() {
  const accounts = parentsAccessCurrentAccounts;
  if (!accounts || accounts.length === 0) {
    alert("Nessun accesso con password salvata da comunicare in questa classe. Aggiungine uno dalla tabella qui sopra.");
    return;
  }
  if (!confirm(`Verranno aperte ${accounts.length} bozze su Gmail (una scheda per genitore). Continuare?`)) {
    return;
  }
  accounts.forEach(({ email, password, studentName }) => {
    window.open(buildParentMailto(email, password, studentName), "_blank", "noopener,noreferrer");
  });
}

/** Copia un testo negli appunti mostrando un breve feedback sul bottone
 *  che ha innescato la copia. */
// (parentsAccessToastTimer è dichiarata in cima al file, prima di init())

/** Mostra un breve avviso non bloccante in cima alla modale accessi
 *  genitori (es. quando un'email viene riusata per un fratello/sorella). */
function showParentsAccessToast(message) {
  const toast = document.getElementById("parentsAccessToast");
  if (!toast) return;
  toast.textContent = "ℹ️ " + message;
  toast.style.display = "";
  clearTimeout(parentsAccessToastTimer);
  parentsAccessToastTimer = setTimeout(() => { toast.style.display = "none"; }, 5000);
}

function copyTextToClipboard(text, triggerBtn) {
  const done = () => {
    if (!triggerBtn) return;
    const original = triggerBtn.textContent;
    triggerBtn.textContent = "✅";
    setTimeout(() => { triggerBtn.textContent = original; }, 1200);
  };
  if (navigator.clipboard && navigator.clipboard.writeText) {
    navigator.clipboard.writeText(text).then(done).catch(() => {
      alert("Impossibile copiare automaticamente. Testo: " + text);
    });
  } else {
    alert("Il tuo browser non supporta la copia automatica. Testo: " + text);
  }
}

/** Costruisce la riga della tabella per un alunno: nome + un blocco per
 *  ciascuna email già collegata (con password copiabile, tasto email e
 *  ✕ per revocare) + mini-form per aggiungerne una nuova. */
function buildParentsAccessRow(student, classItem, accounts) {
  const tr = document.createElement("tr");

  const nameCell = document.createElement("td");
  nameCell.className = "parents-access-name-cell";
  const nameLabel = document.createElement("span");
  nameLabel.textContent = student.name || "";
  nameCell.appendChild(nameLabel);
  const previewBtn = document.createElement("button");
  previewBtn.type = "button";
  previewBtn.className = "parents-access-icon-btn parents-access-preview-btn";
  previewBtn.title = "Anteprima: cosa vede il genitore";
  previewBtn.textContent = "👁️";
  previewBtn.addEventListener("click", () => openParentPreview(student, classItem));
  nameCell.appendChild(previewBtn);
  tr.appendChild(nameCell);

  const emailCell = document.createElement("td");
  emailCell.className = "parents-access-email-cell";

  const list = document.createElement("div");
  list.className = "parents-access-email-list";
  if (accounts.length === 0) {
    const empty = document.createElement("span");
    empty.className = "parents-access-empty";
    empty.textContent = "Nessun accesso";
    list.appendChild(empty);
  } else {
    accounts.forEach(({ parentUid, email, password }) => {
      const item = document.createElement("div");
      item.className = "parents-access-account-item";

      const emailLabel = document.createElement("span");
      emailLabel.className = "parents-access-account-email";
      emailLabel.textContent = email;
      item.appendChild(emailLabel);

      if (password) {
        const pwLabel = document.createElement("code");
        pwLabel.className = "parents-access-account-pw";
        pwLabel.textContent = password;
        item.appendChild(pwLabel);

        const copyBtn = document.createElement("button");
        copyBtn.type = "button";
        copyBtn.className = "parents-access-icon-btn";
        copyBtn.title = "Copia la password";
        copyBtn.textContent = "📋";
        copyBtn.addEventListener("click", () => copyTextToClipboard(password, copyBtn));
        item.appendChild(copyBtn);

        const mailBtn = document.createElement("a");
        mailBtn.className = "parents-access-icon-btn";
        mailBtn.title = "Apri una bozza Gmail per questo genitore";
        mailBtn.textContent = "✉️";
        mailBtn.href = buildParentMailto(email, password, student.name || "");
        mailBtn.target = "_blank";
        mailBtn.rel = "noopener noreferrer";
        item.appendChild(mailBtn);
      } else {
        const noPw = document.createElement("span");
        noPw.className = "parents-access-account-nopw";
        noPw.textContent = "(password non salvata: accesso creato prima dell'aggiornamento)";
        item.appendChild(noPw);
      }

      const removeBtn = document.createElement("button");
      removeBtn.type = "button";
      removeBtn.className = "parents-access-icon-btn parents-access-icon-btn-remove";
      removeBtn.title = "Revoca questo accesso";
      removeBtn.textContent = "✕";
      removeBtn.addEventListener("click", () => revokeParentAccess(parentUid, email, student, classItem));
      item.appendChild(removeBtn);

      list.appendChild(item);
    });
  }
  emailCell.appendChild(list);

  const addRow = document.createElement("div");
  addRow.className = "parents-access-add-row";
  const addInput = document.createElement("input");
  addInput.type = "email";
  addInput.placeholder = "email genitore…";
  addInput.className = "parents-access-add-input";
  const addBtn = document.createElement("button");
  addBtn.type = "button";
  addBtn.className = "btn btn-secondary btn-small parents-access-add-btn";
  addBtn.textContent = "+ Aggiungi";
  const addError = document.createElement("div");
  addError.className = "parents-access-add-error";
  addError.style.display = "none";

  addBtn.addEventListener("click", () => {
    const email = addInput.value.trim();
    addError.style.display = "none";
    if (!email || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      addError.textContent = "Inserisci un'email valida.";
      addError.style.display = "";
      return;
    }
    addBtn.disabled = true;
    addInput.disabled = true;
    createParentAccount(email, student, classItem)
      .then(({ reused }) => {
        addInput.value = "";
        renderParentsAccessTable(classItem);
        renderParentsAccountsList();
        if (reused) {
          // L'email esisteva già (es. un fratello/una sorella): lo segnaliamo
          // brevemente, dato che non è stata generata una password nuova.
          showParentsAccessToast(`"${email}" ha ora accesso anche ai dati di ${student.name}, con la stessa password di prima.`);
        }
      })
      .catch((err) => {
        addBtn.disabled = false;
        addInput.disabled = false;
        addError.textContent = "Errore: " + err.message;
        addError.style.display = "";
      });
  });

  addRow.appendChild(addInput);
  addRow.appendChild(addBtn);
  emailCell.appendChild(addRow);
  emailCell.appendChild(addError);

  tr.appendChild(emailCell);
  return tr;
}

/** Rimuove il collegamento genitore→studente per QUESTO studente. Se
 *  l'accesso era condiviso con altri fratelli/sorelle, l'account resta
 *  attivo per loro; viene eliminato del tutto solo se era l'ultimo
 *  studente collegato. L'account Firebase (email+password) in sé resta
 *  tecnicamente attivo, ma senza collegamento genitori.html non mostra
 *  più alcun dato: la revoca è quindi efficace ai fini pratici. */
function revokeParentAccess(parentUid, email, student, classItem) {
  if (!confirm(`Revocare l'accesso di "${email}" ai dati di ${student.name}?`)) return;
  fbDb.ref(`/parentAccountsByTeacher/${fbUser.uid}/${parentUid}`).once("value")
    .then((snapshot) => {
      const link = snapshot.val();
      const updates = {};
      if (!link) {
        return Promise.resolve();
      }
      const students = normalizeStudentsMap(link);
      delete students[student.id];
      const remainingIds = Object.keys(students);
      if (remainingIds.length === 0) {
        updates[`/parentAccounts/${parentUid}`] = null;
        updates[`/parentAccountsByTeacher/${fbUser.uid}/${parentUid}`] = null;
      } else {
        const newLink = {
          teacherUid: fbUser.uid,
          email: link.email,
          password: link.password || "",
          createdAt: link.createdAt || Date.now(),
          students,
        };
        updates[`/parentAccounts/${parentUid}`] = newLink;
        updates[`/parentAccountsByTeacher/${fbUser.uid}/${parentUid}`] = newLink;
      }
      return fbDb.ref().update(updates);
    })
    .then(() => {
      renderParentsAccessTable(classItem);
      renderParentsAccountsList();
    })
    .catch((err) => {
      alert("Errore durante la revoca: " + err.message);
    });
}

// ── Anteprima genitore: "vedi cosa vede il genitore", con l'accesso da
// insegnante (nessun login come genitore necessario). Legge esattamente
// lo stesso nodo (/publishedGrades) e usa la stessa presentazione a
// schede di genitori.html/genitori.js, riprodotta qui in JS puro perché
// le due pagine non condividono script.
// (parentPreviewDialog è dichiarata in cima al file, prima di init())

// (PARENT_PREVIEW_DISPLAY_MODES è dichiarata in cima al file, prima di init())

/** Crea (una sola volta) la modale di anteprima genitore. */
function initParentPreviewDialog() {
  if (document.getElementById("parentPreviewDialog")) return;

  const dialog = document.createElement("dialog");
  dialog.id = "parentPreviewDialog";
  dialog.innerHTML =
    `<div class="parent-preview-dialog-inner">` +
      `<h3>👁️ Anteprima genitore</h3>` +
      `<p class="settings-hint" id="parentPreviewSubtitle"></p>` +
      `<div class="parent-preview-body" id="parentPreviewBody"></div>` +
      `<div class="parents-access-dialog-actions">` +
        `<button type="button" class="btn btn-secondary btn-small" id="parentPreviewCloseBtn">Chiudi</button>` +
      `</div>` +
    `</div>`;
  document.body.appendChild(dialog);
  parentPreviewDialog = dialog;

  dialog.querySelector("#parentPreviewCloseBtn").addEventListener("click", () => dialog.close());
  dialog.addEventListener("click", (event) => {
    if (event.target === dialog) dialog.close(); // click sullo sfondo
  });
}

/** Apre l'anteprima per uno studente: legge /publishedGrades con la
 *  sessione dell'insegnante (già autorizzata dalle regole del database)
 *  e la mostra con lo stesso layout che vede il genitore su genitori.html.
 *  Mostra solo ciò che è già stato pubblicato, non un'anteprima di
 *  modifiche non ancora salvate con "Pubblica". */
function openParentPreview(student, classItem) {
  if (!fbDb || !fbUser) {
    alert("Devi essere connesso con Google per vedere l'anteprima.");
    return;
  }
  if (!parentPreviewDialog) return;

  const subtitle = document.getElementById("parentPreviewSubtitle");
  if (subtitle) {
    subtitle.textContent =
      `${student.name || ""} — classe ${classItem?.name || ""} · esattamente ciò che un genitore collegato vede oggi (solo le verifiche già pubblicate).`;
  }
  const body = document.getElementById("parentPreviewBody");
  if (body) body.innerHTML = `<p class="parents-access-loading">Caricamento…</p>`;
  parentPreviewDialog.showModal();

  fbDb.ref(`/publishedGrades/${fbUser.uid}/${student.id}`).once("value")
    .then((snapshot) => {
      renderParentPreviewTests(snapshot.val());
    })
    .catch((err) => {
      if (body) {
        body.innerHTML = `<p class="parent-preview-empty">Impossibile caricare l'anteprima (${escapeHtml(err.message)}).</p>`;
      }
    });
}

function renderParentPreviewTests(data) {
  const body = document.getElementById("parentPreviewBody");
  if (!body) return;
  body.innerHTML = "";

  const tests = data ? Object.values(data) : [];
  if (tests.length === 0) {
    body.innerHTML = `<p class="parent-preview-empty">Non ci sono ancora verifiche pubblicate per questo alunno: un genitore vedrebbe una schermata vuota.</p>`;
    return;
  }

  tests
    .sort((a, b) => (b.publishedAt || 0) - (a.publishedAt || 0))
    .forEach((test) => body.appendChild(buildParentPreviewTestCard(test)));
}

/** Ricostruisce la stessa scheda-verifica che genitori.js mostra a un
 *  genitore, a partire dallo stesso snapshot pubblicato. */
function buildParentPreviewTestCard(test) {
  const card = document.createElement("article");
  card.className = "parent-test-card";

  const head = document.createElement("div");
  head.className = "parent-test-head";
  const title = document.createElement("h3");
  title.textContent = test.testTitle || "Verifica";
  head.appendChild(title);
  if (test.subject) {
    const subject = document.createElement("span");
    subject.className = "parent-test-subject";
    subject.textContent = test.subject;
    head.appendChild(subject);
  }
  card.appendChild(head);

  if (test.finalScore !== null && test.finalScore !== undefined && test.finalScore !== "") {
    const finalWrap = document.createElement("div");
    finalWrap.className = "parent-final-score";
    finalWrap.innerHTML =
      `<span class="parent-final-score-label">Voto finale</span>` +
      `<span class="parent-final-score-value">${escapeHtml(String(test.finalScore))}</span>`;
    if (test.bonus && test.bonus.text) {
      const bonusEl = document.createElement("span");
      bonusEl.className = "parent-final-bonus" + (Number(test.bonus.value) < 0 ? " is-malus" : "");
      bonusEl.textContent =
        `${test.bonus.label || (Number(test.bonus.value) < 0 ? "Malus" : "Bonus")}: ${test.bonus.text}` +
        (test.bonus.note ? ` — ${test.bonus.note}` : "");
      finalWrap.appendChild(bonusEl);
    }
    card.appendChild(finalWrap);
  }

  const sections = Array.isArray(test.sections) ? test.sections : Object.values(test.sections || {});
  const visibleSections = sections.filter((s) => s && s.mode !== "hidden");
  if (visibleSections.length > 0) {
    const sectionsWrap = document.createElement("div");
    sectionsWrap.className = "parent-test-sections";
    visibleSections.forEach((section) => {
      const row = document.createElement("div");
      row.className = "parent-test-section-row mode-" + section.mode;
      const label = document.createElement("span");
      label.className = "parent-test-section-label";
      label.textContent = section.name || "Sezione";
      row.appendChild(label);

      const value = document.createElement("span");
      value.className = "parent-test-section-value";
      if (section.mode === "grade") {
        value.textContent = `${formatMaybeNumberPreview(section.score)} / ${formatMaybeNumberPreview(section.max)}`;
      } else {
        value.textContent = PARENT_PREVIEW_DISPLAY_MODES[section.mode]?.label || "";
      }
      row.appendChild(value);

      sectionsWrap.appendChild(row);
    });
    card.appendChild(sectionsWrap);
  }

  if (test.rubric && Array.isArray(test.rubric.sections) && test.rubric.sections.length > 0) {
    card.appendChild(buildParentRubricTable(test.rubric));
  }

  if (test.generalComment) {
    const commentBox = document.createElement("div");
    commentBox.className = "parent-test-comment";
    commentBox.textContent = test.generalComment;
    card.appendChild(commentBox);
  }

  if (test.publishedAt) {
    const dateEl = document.createElement("div");
    dateEl.className = "parent-test-date";
    dateEl.textContent = "Pubblicato il " + formatParentPreviewDate(test.publishedAt);
    card.appendChild(dateEl);
  }

  return card;
}

/** Ricostruisce, in sola lettura, l'INTERA Griglia di valutazione così
 *  come l'ha vista scrivere il docente: stesse sezioni/sottosezioni,
 *  stesse righe di voto (0..max), stessi giudizi — ma senza input
 *  modificabili e senza placeholder "Giudizio…" nelle celle vuote (le
 *  celle senza giudizio scritto restano semplicemente vuote). La cella
 *  corrispondente al voto ottenuto dallo studente in quella colonna è
 *  evidenziata. Usata sia dall'anteprima del docente (app.js) sia dalla
 *  pagina genitori.html (dove esiste una copia identica di questa
 *  funzione, perché le due pagine non condividono script). */
function buildParentRubricTable(rubric) {
  const wrap = document.createElement("div");
  wrap.className = "parent-test-rubric";
  const title = document.createElement("h4");
  title.className = "parent-test-rubric-title";
  title.textContent = "📐 Griglia di valutazione";
  wrap.appendChild(title);

  const tableWrap = document.createElement("div");
  tableWrap.className = "parent-rubric-table-wrap";
  const table = document.createElement("table");
  table.className = "parent-rubric-table";

  const thead = document.createElement("thead");
  const headerRow = document.createElement("tr");
  const subHeaderRow = document.createElement("tr");

  const voteTh = document.createElement("th");
  voteTh.textContent = "Voto";
  voteTh.rowSpan = 2;
  voteTh.className = "parent-rubric-vote-col";
  headerRow.appendChild(voteTh);

  rubric.sections.forEach((section) => {
    const sectionTh = document.createElement("th");
    sectionTh.colSpan = section.subsections.length;
    sectionTh.textContent = section.name || "Sezione";
    headerRow.appendChild(sectionTh);

    section.subsections.forEach((sub, idx) => {
      const isLast = idx === section.subsections.length - 1;
      const subTh = document.createElement("th");
      subTh.className = "parent-rubric-subheader" + (isLast ? " section-divider" : "");
      subTh.innerHTML =
        `${escapeHtml(sub.name || "Sub")} <span class="parent-rubric-max-badge">/${escapeHtml(String(sub.max))}</span>`;
      subHeaderRow.appendChild(subTh);
    });
  });
  thead.appendChild(headerRow);
  thead.appendChild(subHeaderRow);
  table.appendChild(thead);

  const tbody = document.createElement("tbody");
  for (let voteValue = 0; voteValue <= rubric.maxRow; voteValue++) {
    const row = document.createElement("tr");
    const voteTd = document.createElement("td");
    voteTd.className = "parent-rubric-vote-cell";
    voteTd.textContent = voteValue;
    row.appendChild(voteTd);

    rubric.sections.forEach((section) => {
      section.subsections.forEach((sub, idx) => {
        const isLast = idx === section.subsections.length - 1;
        const td = document.createElement("td");
        td.className = "parent-rubric-cell" + (isLast ? " section-divider" : "");
        const subMaxNum = Number(sub.max);

        if (voteValue > subMaxNum) {
          td.classList.add("parent-rubric-cell-disabled");
          td.textContent = "—";
        } else {
          // Nessun placeholder: cella vuota se il docente non ha scritto nulla per questo voto.
          td.textContent = (sub.judgments && sub.judgments[String(voteValue)]) || "";
          if (sub.studentScore !== null && sub.studentScore !== undefined && Number(sub.studentScore) === voteValue) {
            td.classList.add("parent-rubric-cell-achieved");
            td.title = "Il voto ottenuto in questa colonna";
          }
        }
        row.appendChild(td);
      });
    });
    tbody.appendChild(row);
  }
  table.appendChild(tbody);

  tableWrap.appendChild(table);
  wrap.appendChild(tableWrap);
  return wrap;
}

function formatMaybeNumberPreview(value) {
  if (value === null || value === undefined || value === "") return "–";
  return value;
}

function formatParentPreviewDate(timestamp) {
  try {
    return new Date(timestamp).toLocaleString("it-IT", {
      day: "2-digit", month: "2-digit", year: "numeric", hour: "2-digit", minute: "2-digit",
    });
  } catch (e) {
    return "";
  }
}

function escapeHtml(str) {
  if (str === null || str === undefined) return "";
  return String(str)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

// =====================================================================
//  MULTI-SELECTION & COPY/PASTE FUNCTIONALITY
//  Permette di selezionare più celle e copiarle/incollarle come Excel
//  (selectionState è dichiarata in cima al file, prima di init())
// =====================================================================

/**
 * Inizializza la multi-selezione per un input della tabella.
 * Logica:
 * - Click semplice       → focus normale, nessuna interferenza
 * - Shift+Click          → range selection
 * - Ctrl+Click           → toggle selezione singola
 * - Mousedown + trascinamento → selezione rettangolare
 */
function initializeInputSelection(input) {
  input.addEventListener("mousedown", (event) => {
    if (event.button !== 0) return;

    if (event.shiftKey && selectionState.startInput) {
      // Shift+Click: seleziona il range, ma lascia il focus all'input
      selectRangeBetween(selectionState.startInput, input);
      event.preventDefault();
      return;
    }

    if (event.ctrlKey || event.metaKey) {
      // Ctrl+Click: toggle cella singola senza perdere il focus
      toggleInputSelection(input);
      event.preventDefault();
      return;
    }

    // Click semplice: NON fare nulla qui — lascia che il browser gestisca
    // focus e cursor normalmente. Pulisci la selezione visiva solo su focus,
    // così non interferisce con la digitazione.
    selectionState.startInput = input;
    selectionState.isSelecting = false;

    // Inizia il drag solo se il mouse si muove mentre il tasto è premuto
    const onMouseMove = () => {
      if (!selectionState.isSelecting) {
        selectionState.isSelecting = true;
        clearSelection();
        addToSelection(input);
      }
    };

    const onMouseUp = () => {
      selectionState.isSelecting = false;
      document.removeEventListener("mousemove", onMouseMove);
      document.removeEventListener("mouseup", onMouseUp);
    };

    document.addEventListener("mousemove", onMouseMove);
    document.addEventListener("mouseup", onMouseUp);
  });

  input.addEventListener("focus", () => {
    // Se non siamo in drag, in navigazione frecce, e nessuna selezione attiva su questo input, pulisci
    if (!selectionState.isSelecting && !isNavigatingWithArrows && !selectionState.selectedInputs.has(input)) {
      clearSelection();
    }
    selectionState.startInput = input;
  });

  // Estendi la selezione durante il trascinamento
  input.addEventListener("mouseover", () => {
    if (!selectionState.isSelecting) return;
    if (selectionState.startInput && input !== selectionState.startInput) {
      selectRangeBetween(selectionState.startInput, input);
    }
  });
}

/** È una cella voto della tabella (non nome studente, non checkbox)? */
function isScoreInput(el) {
  return Boolean(el && el.classList && el.classList.contains("score-input") && gradeTable.contains(el));
}

/** Campo in cui si scrive (dove Ctrl+Z/C/V devono restare quelli del browser). */
function isEditableField(el) {
  if (!el) return false;
  if (el.isContentEditable) return true;
  if (el.tagName === "TEXTAREA" || el.tagName === "SELECT") return true;
  if (el.tagName !== "INPUT") return false;
  return !["checkbox", "radio", "button", "submit", "reset", "file", "color", "range"].includes(el.type);
}

/**
 * Prima di selezionare una riga/colonna intera: se si stava scrivendo in una
 * cella, la si chiude (salva il voto) così la selezione non viene persa.
 */
function prepareHeaderSelection() {
  const el = document.activeElement;
  if (el && gradeTable.contains(el) && el.tagName === "INPUT") el.blur();
}

/** Posizioni [riga, colonna] delle celle selezionate (per ripristinarle dopo un re-render). */
function getSelectionCoords() {
  const coords = [];
  selectionState.selectedInputs.forEach((input) => {
    const cell = input.closest("td");
    const row = input.closest("tr");
    if (!cell || !row || !row.parentElement) return;
    coords.push([
      Array.from(row.parentElement.children).indexOf(row),
      Array.from(row.children).indexOf(cell),
    ]);
  });
  return coords;
}

function restoreSelectionCoords(coords) {
  if (!coords || !coords.length) return;
  const rows = Array.from(gradeTable.querySelectorAll("tbody tr"));
  coords.forEach(([r, c]) => {
    const cell = rows[r] && rows[r].children[c];
    const input = cell && cell.querySelector("input.score-input");
    if (input) addToSelection(input);
  });
}

/**
 * Aggiunge un input alla selezione e lo evidenzia
 */
function addToSelection(input) {
  if (!isScoreInput(input)) return;
  selectionState.selectedInputs.add(input);
  input.classList.add("selected");
}

/**
 * Rimuove un input dalla selezione
 */
function removeFromSelection(input) {
  selectionState.selectedInputs.delete(input);
  input.classList.remove("selected");
}

/**
 * Alterna lo stato di selezione di un input (Ctrl+Click)
 */
function toggleInputSelection(input) {
  if (selectionState.selectedInputs.has(input)) {
    removeFromSelection(input);
  } else {
    addToSelection(input);
  }
  selectionState.startInput = input;
}

/**
 * Seleziona tutti gli input tra due celle (Shift+Click o range selection)
 */
function selectRangeBetween(input1, input2) {
  const table = gradeTable;
  const rows = Array.from(table.querySelectorAll("tbody tr"));
  
  // Trova i due input nella tabella
  let start = -1, end = -1;
  let startCol = -1, endCol = -1;
  
  rows.forEach((row, rowIdx) => {
    const cells = Array.from(row.querySelectorAll("td"));
    cells.forEach((cell, colIdx) => {
      const cellInput = cell.querySelector("input");
      if (cellInput === input1) {
        start = rowIdx;
        startCol = colIdx;
      }
      if (cellInput === input2) {
        end = rowIdx;
        endCol = colIdx;
      }
    });
  });
  
  if (start === -1 || end === -1 || startCol === -1 || endCol === -1) return;
  
  // Normalizza start/end (il range può andare in qualsiasi direzione)
  const minRow = Math.min(start, end);
  const maxRow = Math.max(start, end);
  const minCol = Math.min(startCol, endCol);
  const maxCol = Math.max(startCol, endCol);
  
  // Seleziona tutti gli input nel rettangolo
  clearSelection();
  for (let r = minRow; r <= maxRow; r++) {
    const cells = Array.from(rows[r].querySelectorAll("td"));
    for (let c = minCol; c <= maxCol; c++) {
      if (cells[c]) {
        const cellInput = cells[c].querySelector("input");
        if (cellInput) {
          addToSelection(cellInput);
        }
      }
    }
  }
}

/**
 * Seleziona tutti gli input di UNA colonna (stesso indice in ogni riga del
 * tbody), come cliccare l'intestazione di colonna in Excel.
 */
function selectEntireColumn(colIdx) {
  const rows = Array.from(gradeTable.querySelectorAll("tbody tr"));
  clearSelection();
  rows.forEach((row) => {
    const cells = Array.from(row.querySelectorAll("td"));
    const cell = cells[colIdx];
    const input = cell && cell.querySelector("input");
    if (input) addToSelection(input);
  });
}

/**
 * Seleziona tutti i voti di UNA riga (studente), come cliccare il numero di
 * riga in Excel. Nome e checkbox restano fuori (addToSelection li scarta).
 */
function selectEntireRow(rowIdx) {
  const row = gradeTable.querySelectorAll("tbody tr")[rowIdx];
  clearSelection();
  if (!row) return;
  row.querySelectorAll("input.score-input").forEach((input) => addToSelection(input));
}

/** Svuota tutte le celle selezionate (Ctrl+X, Canc): un solo passo di Ctrl+Z. */
function clearSelectedCells() {
  let changed = false;
  selectionState.selectedInputs.forEach((input) => {
    if (input.disabled || input.value === "") return;
    input.value = "";
    input.dispatchEvent(new Event("input", { bubbles: true }));
    changed = true;
  });
  if (!changed) return;
  saveState();
  render();
}

/**
 * Cancella tutta la selezione
 */
function clearSelection() {
  selectionState.selectedInputs.forEach((input) => {
    input.classList.remove("selected");
  });
  selectionState.selectedInputs.clear();
}

/**
 * Copia i valori delle celle selezionate negli appunti
 * Formato: tab-separated per righe, newline-separated per colonne
 */
function copySelectedCells() {
  if (selectionState.selectedInputs.size === 0) {
    return;
  }
  
  // Estrai gli input selezionati dalla tabella mantenendo la struttura
  const table = gradeTable;
  const rows = Array.from(table.querySelectorAll("tbody tr"));
  const clipboard = [];
  const layout = { rows: new Set(), cols: new Set() };
  
  rows.forEach((row, rowIdx) => {
    const cells = Array.from(row.querySelectorAll("td"));
    cells.forEach((cell, colIdx) => {
      const cellInput = cell.querySelector("input");
      if (cellInput && selectionState.selectedInputs.has(cellInput)) {
        layout.rows.add(rowIdx);
        layout.cols.add(colIdx);
        clipboard.push({
          row: rowIdx,
          col: colIdx,
          value: cellInput.value || "",
        });
      }
    });
  });
  
  // Converti in formato tab-separated per Excel
  if (clipboard.length > 0) {
    const minRow = Math.min(...layout.rows);
    const minCol = Math.min(...layout.cols);
    const maxRow = Math.max(...layout.rows);
    const maxCol = Math.max(...layout.cols);
    
    const lines = [];
    for (let r = minRow; r <= maxRow; r++) {
      const line = [];
      for (let c = minCol; c <= maxCol; c++) {
        const cell = clipboard.find(item => item.row === r && item.col === c);
        line.push(cell ? cell.value : "");
      }
      lines.push(line.join("\t"));
    }
    
    selectionState.clipboard = lines.join("\n");
    selectionState.clipboardLayout = {
      rows: Array.from(layout.rows),
      cols: Array.from(layout.cols),
    };

    // Copia anche negli appunti di sistema (per incollare in Excel/Fogli).
    // Il textarea "ruba" il focus: la flag evita che il blur ridisegni la
    // tabella, e poi il focus torna dov'era.
    const prevFocus = document.activeElement;
    isNavigatingWithArrows = true;
    const ta = document.createElement("textarea");
    ta.value = selectionState.clipboard;
    ta.style.cssText = "position:fixed;opacity:0;pointer-events:none;top:0;left:0;";
    document.body.appendChild(ta);
    ta.focus();
    ta.select();
    try { document.execCommand("copy"); } catch (e) {}
    document.body.removeChild(ta);
    if (prevFocus && prevFocus !== document.body && document.contains(prevFocus)) {
      try { prevFocus.focus(); } catch (e) {}
    }
    isNavigatingWithArrows = false;
  }
}

/** Posizione [riga, colonna] della cella in alto a sinistra della selezione. */
function getSelectionTopLeft() {
  const coords = getSelectionCoords();
  if (!coords.length) return null;
  return [Math.min(...coords.map((c) => c[0])), Math.min(...coords.map((c) => c[1]))];
}

/**
 * Incolla i valori degli appunti a partire dalla cella in alto a sinistra
 * della selezione (riga/colonna intera selezionata) oppure, se non c'è
 * selezione, dalla cella in cui si sta scrivendo. Un solo valore copiato e
 * più celle selezionate → lo ripete in tutte, come Excel.
 * Tutto l'incolla è UN solo passo di Ctrl+Z.
 */
function pasteSelectedCells(focusedInput) {
  if (!selectionState.clipboard) {
    return;
  }

  const rows = Array.from(gradeTable.querySelectorAll("tbody tr"));
  const lines = selectionState.clipboard.split("\n").map((line) => line.split("\t"));
  const isSingleValue = lines.length === 1 && lines[0].length === 1;

  const pasteInto = (targetInput, value) => {
    if (!isScoreInput(targetInput) || targetInput.disabled) return;
    targetInput.value = value;
    targetInput.dispatchEvent(new Event("input", { bubbles: true }));
  };

  if (isSingleValue && selectionState.selectedInputs.size > 1) {
    selectionState.selectedInputs.forEach((input) => pasteInto(input, lines[0][0]));
  } else {
    let startRow = -1, startCol = -1;
    const topLeft = getSelectionTopLeft();
    if (topLeft) {
      [startRow, startCol] = topLeft;
    } else if (focusedInput) {
      const row = focusedInput.closest("tr");
      const cell = focusedInput.closest("td");
      startRow = rows.indexOf(row);
      startCol = row ? Array.from(row.children).indexOf(cell) : -1;
    }
    if (startRow === -1 || startCol === -1) return;

    lines.forEach((values, lineIdx) => {
      const targetRow = rows[startRow + lineIdx];
      if (!targetRow) return;
      values.forEach((value, valueIdx) => {
        const targetCell = targetRow.children[startCol + valueIdx];
        if (targetCell) pasteInto(targetCell.querySelector("input"), value);
      });
    });
  }

  saveState();
  render();
}


// =====================================================================
//  COLORI CLASSI DA CLASSROOM MANAGER  ·  BONUS/MALUS DELLA SPUNTA ⌛
//  Solo "function": niente let/const a livello di file, perché init()
//  parte a inizio file e andrebbero in TDZ.
// =====================================================================

/** "#abc" / "abc" / "#aabbcc" → "#aabbcc". Se non è un colore esadecimale → null. */
function normalizeHexColor(value) {
  if (typeof value !== "string") return null;
  let v = value.trim();
  if (/^([0-9a-f]{3}|[0-9a-f]{6})$/i.test(v)) v = "#" + v;
  if (/^#[0-9a-f]{3}$/i.test(v)) v = "#" + v.slice(1).split("").map((c) => c + c).join("");
  return /^#[0-9a-f]{6}$/i.test(v) ? v.toLowerCase() : null;
}

/** Colore di una classe: quello di Classroom Manager ha la precedenza, poi quello locale. */
function getClassColor(classId) {
  if (classId === null || classId === undefined) return null;
  const id = String(classId);
  return (state._cmClassColors && state._cmClassColors[id])
    || (state.settings && state.settings.classColors && state.settings.classColors[id])
    || null;
}

/** Impostazioni (materie, categorie, colori classi) nella forma attesa, anche se Firebase ha omesso array/oggetti vuoti. */
function normalizeSettings(raw) {
  const s = raw && typeof raw === "object" ? raw : {};
  return {
    ...s,
    subjects: firebaseToArray(s.subjects),
    categories: firebaseToArray(s.categories),
    subsectionCategories: s.subsectionCategories ? firebaseToArray(s.subsectionCategories) : [...DEFAULT_SUBSECTION_CATEGORIES],
    classColors: s.classColors && typeof s.classColors === "object" ? s.classColors : {},
  };
}

// ── Bonus / malus della spunta ⌛ ────────────────────────────────────

/** Bonus (o malus, se negativo) impostato per la verifica. 0 = la spunta non cambia il voto. */
function getCheckBonus(test) {
  const n = parseNumber(test && test.checkBonus);
  return n === null || !isFinite(n) ? 0 : n;
}

function formatCheckBonus(n) {
  if (!n) return "";
  const abs = Math.abs(n);
  const whole = Math.floor(abs);
  const frac = Math.round((abs - whole) * 100) / 100;
  const glyph = { 0.25: "¼", 0.5: "½", 0.75: "¾" }[frac];
  const body = glyph !== undefined
    ? (whole > 0 ? String(whole) + glyph : glyph)
    : String(Math.round(abs * 100) / 100);
  return (n > 0 ? "+" : "−") + body;
}

/** Lo studente ha una scelta sua (diversa da quella generale della verifica)? */
function hasStudentOwnCheckBonus(student, test) {
  const data = student?.checks?.[test?.id];
  const own = parseNumber(data?.bonus);
  return own !== null && isFinite(own);
}

/** Cosa fa la spunta a QUESTO studente: la sua scelta, altrimenti quella generale. */
function getStudentCheckBonusSetting(student, test) {
  if (!test) return 0;
  if (hasStudentOwnCheckBonus(student, test)) {
    return parseNumber(student.checks[test.id].bonus);
  }
  return getCheckBonus(test);
}

/** Bonus/malus realmente applicato a uno studente: vale solo se la spunta è attiva. */
function getStudentCheckBonus(student, test) {
  if (!test) return 0;
  const data = student && student.checks && student.checks[test.id];
  if (!data || !data.checked) return 0;
  return getStudentCheckBonusSetting(student, test);
}

/** Segna la cella FINAL (piccola etichetta +0.5 / −1 nell'angolo + tooltip). */
function markFinalCellBonus(finalCell, student, test) {
  const applied = getStudentCheckBonus(student, test);
  finalCell.classList.toggle("has-check-bonus", applied !== 0);
  finalCell.classList.toggle("has-check-malus", applied < 0);
  if (applied !== 0) {
    finalCell.dataset.bonus = formatCheckBonus(applied);
    finalCell.title = `Include ${formatCheckBonus(applied)} (${test.checkboxLabel || "spunta"})`;
  } else {
    delete finalCell.dataset.bonus;
  }
}

function closeCheckBonusMenu() {
  const el = openCheckBonusMenu._el;
  const onClose = openCheckBonusMenu._onClose;
  if (el) el.remove();
  openCheckBonusMenu._el = null;
  openCheckBonusMenu._anchor = null;
  openCheckBonusMenu._onClose = null;
  document.removeEventListener("mousedown", onCheckBonusMenuOutside, true);
  document.removeEventListener("keydown", onCheckBonusMenuKey, true);
  window.removeEventListener("resize", onCheckBonusMenuScrollOrResize);
  window.removeEventListener("scroll", onCheckBonusMenuScrollOrResize, true);
  if (typeof onClose === "function") onClose();
}

function onCheckBonusMenuOutside(e) {
  const el = openCheckBonusMenu._el;
  const anchor = openCheckBonusMenu._anchor;
  if (!el || el.contains(e.target)) return;
  if (anchor && anchor.contains(e.target)) return; // ci pensa il click sul pulsante (apre/chiude)
  closeCheckBonusMenu();
}

function onCheckBonusMenuKey(e) {
  if (e.key === "Escape") closeCheckBonusMenu();
}

/** Scroll/resize chiudono il menu, ma NON mentre scrivi il commento
 *  (su tablet la tastiera che si apre fa un resize). */
function onCheckBonusMenuScrollOrResize(e) {
  const el = openCheckBonusMenu._el;
  if (!el) return;
  if (e && e.target && e.target !== window && e.target !== document && el.contains(e.target)) return;
  if (el.contains(document.activeElement)) return;
  closeCheckBonusMenu();
}

/** Scelta generale della verifica (clessidra in intestazione). */
function applyCheckBonus(testId, value) {
  const test = state.tests.find((t) => t.id === testId);
  if (!test) return;
  test.checkBonus = value; // 0 = nessun effetto
  saveState();
  closeCheckBonusMenu();
  render();
}

/** Scelta del singolo studente. value = null → torna alla scelta generale. */
function applyStudentCheckBonus(student, testId, value) {
  if (!student.checks) student.checks = {};
  if (!student.checks[testId]) student.checks[testId] = { checked: false, note: "" };
  student.checks[testId].bonus = value;
  saveState();
  closeCheckBonusMenu();
  render();
}

/**
 * Menu della spunta.
 * - Senza studente: scelta generale per tutta la verifica (clessidra).
 * - Con studente: scelta solo per lui/lei + spazio per il commento.
 */
function openCheckBonusMenu(anchor, test, student = null) {
  closeCheckBonusMenu();
  const isStudentMenu = Boolean(student);
  const generalBonus = getCheckBonus(test);
  const current = isStudentMenu ? getStudentCheckBonusSetting(student, test) : generalBonus;
  const apply = (value) =>
    isStudentMenu ? applyStudentCheckBonus(student, test.id, value) : applyCheckBonus(test.id, value);

  const menu = document.createElement("div");
  menu.className = "check-bonus-menu" + (isStudentMenu ? " is-student" : "");
  menu.setAttribute("role", "dialog");

  const title = document.createElement("div");
  title.className = "check-bonus-menu-title";
  title.textContent = isStudentMenu
    ? `${student.name || "Studente"}: con la spunta il voto cambia di…`
    : "Con la spunta il voto cambia di… (per tutti)";
  menu.appendChild(title);

  const grid = document.createElement("div");
  grid.className = "check-bonus-menu-grid";
  [1, 0.5, 0.25, -0.25, -0.5, -1].forEach((value) => {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "check-bonus-opt " + (value > 0 ? "is-bonus" : "is-malus") + (value === current ? " selected" : "");
    btn.textContent = formatCheckBonus(value);
    btn.addEventListener("click", () => apply(value));
    grid.appendChild(btn);
  });
  menu.appendChild(grid);

  const noneBtn = document.createElement("button");
  noneBtn.type = "button";
  noneBtn.className = "check-bonus-opt is-none" + (current === 0 ? " selected" : "");
  noneBtn.textContent = "Non cambia (solo spunta)";
  noneBtn.addEventListener("click", () => apply(0));
  menu.appendChild(noneBtn);

  // Studente con scelta propria: pulsante per tornare a quella generale
  if (isStudentMenu && hasStudentOwnCheckBonus(student, test)) {
    const resetBtn = document.createElement("button");
    resetBtn.type = "button";
    resetBtn.className = "check-bonus-reset";
    resetBtn.textContent = `↺ Come gli altri (${formatCheckBonus(generalBonus) || "non cambia"})`;
    resetBtn.addEventListener("click", () => apply(null));
    menu.appendChild(resetBtn);
  }

  const customRow = document.createElement("div");
  customRow.className = "check-bonus-custom";
  const customLabel = document.createElement("span");
  customLabel.textContent = "Altro:";
  const customInput = document.createElement("input");
  customInput.type = "number";
  customInput.step = "0.25";
  customInput.min = "-10";
  customInput.max = "10";
  customInput.placeholder = "es. 0.75";
  const customOk = document.createElement("button");
  customOk.type = "button";
  customOk.className = "check-bonus-custom-ok";
  customOk.textContent = "OK";
  const applyCustom = () => {
    const n = parseNumber(customInput.value);
    if (n === null || !isFinite(n)) { customInput.focus(); return; }
    apply(Math.max(-10, Math.min(10, n)));
  };
  customOk.addEventListener("click", applyCustom);
  customInput.addEventListener("keydown", (e) => { if (e.key === "Enter") { e.preventDefault(); applyCustom(); } });
  customRow.appendChild(customLabel);
  customRow.appendChild(customInput);
  customRow.appendChild(customOk);
  menu.appendChild(customRow);

  if (isStudentMenu) {
    // Spazio per il commento (al posto della nota informativa)
    if (!student.checks) student.checks = {};
    if (!student.checks[test.id]) student.checks[test.id] = { checked: false, note: "" };
    const checkData = student.checks[test.id];
    const originalNote = checkData.note || "";

    const commentLabel = document.createElement("label");
    commentLabel.className = "check-bonus-comment-label";
    commentLabel.textContent = "💬 Commento";
    const commentBox = document.createElement("textarea");
    commentBox.className = "check-bonus-comment";
    commentBox.rows = 2;
    commentBox.placeholder = "es. mezzo voto in meno perché hai consegnato con 1 giorno di ritardo";
    commentBox.value = originalNote;
    commentBox.addEventListener("input", (e) => {
      checkData.note = e.target.value;
    });
    commentLabel.appendChild(commentBox);
    menu.appendChild(commentLabel);

    // Il commento si salva quando il menu si chiude (clic fuori, Esc o una scelta)
    openCheckBonusMenu._onClose = () => {
      checkData.note = (checkData.note || "").trim();
      if (checkData.note !== originalNote) {
        saveState();
        render();
      }
    };
  } else {
    const note = document.createElement("div");
    note.className = "check-bonus-menu-note";
    note.textContent = "Vale per tutti. Puoi cambiarlo per un singolo studente dal triangolino nella sua cella. Il voto resta sempre tra 0 e 10.";
    menu.appendChild(note);
  }

  document.body.appendChild(menu);

  // Posizione: sotto il triangolino, dentro lo schermo
  const r = anchor.getBoundingClientRect();
  const mw = menu.offsetWidth;
  const mh = menu.offsetHeight;
  let left = r.right - mw; // allineato al triangolino
  left = Math.max(8, Math.min(left, window.innerWidth - mw - 8));
  let top = r.bottom + 6;
  if (top + mh > window.innerHeight - 8) top = Math.max(8, r.top - mh - 6);
  menu.style.left = left + "px";
  menu.style.top = top + "px";

  openCheckBonusMenu._el = menu;
  openCheckBonusMenu._anchor = anchor;
  document.addEventListener("mousedown", onCheckBonusMenuOutside, true);
  document.addEventListener("keydown", onCheckBonusMenuKey, true);
  window.addEventListener("resize", onCheckBonusMenuScrollOrResize);
  window.addEventListener("scroll", onCheckBonusMenuScrollOrResize, true);
}

// ── "Facilitata" per singola verifica ────────────────────────────────
// Non è più un flag dello studente: dice se, PER QUESTA verifica, ha ricevuto
// la versione facilitata. Si appoggia su student.testVersions[testId], la
// stessa mappa che legge anche Classroom Manager per calcolare i voti.

function isStudentFacilitated(student, test) {
  if (!student || !test) return false;
  const facilitatedId = getFacilitatedVersionId(test);
  const defaultId = getDefaultVersion(test)?.id ?? null;
  if (!facilitatedId || facilitatedId === defaultId) return false;
  return getStudentVersionId(student, test.id, defaultId) === facilitatedId;
}

function setStudentFacilitated(student, test, value) {
  if (!student || !test) return;
  const defaultId = getDefaultVersion(test)?.id ?? null;
  setStudentVersionId(student, test.id, value ? getFacilitatedVersionId(test) : defaultId);
}

/**
 * Una tantum: chi aveva il vecchio flag globale "DSA/104" viene segnato come
 * facilitato su tutte le verifiche già esistenti (per non cambiare nulla di ciò
 * che vedevi finora). Poi il flag globale si azzera e vale solo la scelta
 * per-verifica. Parte solo quando classi e verifiche sono arrivate da Firebase.
 */
function migrateLegacyFacilitated() {
  if (!state._gradingFromFirebase || !state.classes.length) return;
  let changed = false;
  state.classes.forEach((cls) => {
    cls.students.forEach((student) => {
      if (student.facilitated !== true) return;
      state.tests.forEach((test) => {
        const facilitatedId = getFacilitatedVersionId(test);
        if (!facilitatedId) return;
        if (!student.testVersions) student.testVersions = {};
        if (student.testVersions[test.id] === undefined) student.testVersions[test.id] = facilitatedId;
      });
      student.facilitated = false;
      changed = true;
    });
  });
  if (changed) {
    state._studentFacilitated = {};
    saveState();
  }
}