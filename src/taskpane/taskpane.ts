import { getToken, setToken, getAnthropicKey, setAnthropicKey, getKuerzelListe, setKuerzelListe } from "../lib/settings";
import {
  brauchtNotiz, ohnePrivat, ProjektInfo, parseKuerzelListe, personenDerMail, notizErstellen, labelFuer, buildNotiz, outlookLink,
  offeneKuerzel, kuerzelEinsetzen, namensWarnung, listeErgaenzen, NotizAntwort, Person,
} from "../lib/cmiNotiz";
import { summarizeMail } from "../lib/summarize";
import { getAllTasks, getProjects, createTask, deleteComment, addTextComment, isAuthError, getTasksByFilter, TodoistTask } from "../lib/todoist";
import { readAndPrepareCurrentMail, prepareMail, attachPreparedToTask, PreparedMail, MAX_BYTES, htmlToText, formatMailDate } from "../lib/attachToTask";
import { MailData } from "../lib/emlBuilder";
import { priorityColor, taskDeepLink, isMobileHost, todayIso, filterTasks, extractMailKeywords, suggestTasks, moveSelection, buildNewTaskOptions, DueChip } from "./taskLogic";

// Standardansicht (leeres Suchfeld): alles Faellige, server-seitig via /tasks/filter.
// Seit 30.11.2026 generisch fuer alle Nutzer:innen: nicht mehr nur Projekte mit «CMI» im
// Namen, sondern alles ausser Projekten unter «Privat» (client-seitig via ohnePrivat).
const FILTER_LABEL = "Heute fällig";
const FILTER_QUERY = "today | overdue";

let busy = false;
let searchWired = false;
let prepared: PreparedMail | null = null;
let mailData: MailData | null = null;
let projectNames: Record<string, string> = {};
let projekte: Record<string, ProjektInfo> = {}; // Name + Elternprojekt, fuer brauchtNotiz
let allTasks: TodoistTask[] = [];      // alle offenen Tasks: Basis fuer Suche + Vorschlaege
let cmiFilterTasks: TodoistTask[] = []; // Tasks des Filters FILTER_NAME: Standardansicht-Liste
let filterIssue = "";                    // sichtbarer Grund, falls der Filter nicht geladen werden konnte
let selectedIndex = 0;
let mobile = false; // Outlook auf iOS/Android, gesetzt in Office.onReady

function $(id: string): HTMLElement { return document.getElementById(id)!; }

function openExternal(url: string): void {
  window.open(url, "_blank", "noopener");
}

function openInTodoist(taskId: string): void {
  openExternal(taskDeepLink(taskId, mobile));
}

function visibleRows(): HTMLButtonElement[] {
  return Array.from($("task-groups").querySelectorAll<HTMLButtonElement>(".task-row"));
}

function applySelection(): void {
  const rows = visibleRows();
  rows.forEach((r, i) => r.classList.toggle("selected", i === selectedIndex));
  const sel = rows[selectedIndex];
  if (sel) sel.scrollIntoView({ block: "nearest" });
}

function setStatus(msg: string, kind: "" | "ok" | "err" = "", cause?: unknown): void {
  const el = $("status");
  el.textContent = msg;
  el.className = kind;
  if (kind === "err") { if (cause !== undefined) console.error(msg, cause); else console.error(msg); }
}

function showTokenSection(): void { $("token-section").hidden = false; $("task-section").hidden = true; }
function showTaskSection(): void { $("token-section").hidden = true; $("task-section").hidden = false; }

function renderContextBar(): void {
  if (!prepared) return;
  $("context-subject").textContent = prepared.subject || "(kein Betreff)";
  $("context-bar").hidden = false;
}

// Outlook mobile kann Anhaenge nicht lesen: offen sagen, was im .eml fehlt.
function renderSkippedHint(): void {
  const hint = $("skipped-hint");
  const names = mailData?.skippedAttachments ?? [];
  hint.textContent = names.length
    ? `Auf dem Handy ohne Anhänge (${names.length}): ${names.join(", ")}`
    : "";
  hint.hidden = names.length === 0;
}

function renderSizeWarning(): void {
  const warn = $("size-warning");
  warn.innerHTML = "";
  if (prepared && prepared.sizeBytes > MAX_BYTES) {
    const text = document.createElement("span");
    text.textContent = `Mail ist ${(prepared.sizeBytes / 1024 / 1024).toFixed(1)} MB gross (Todoist erlaubt max 25 MB). `;
    warn.appendChild(text);
    if (mailData && mailData.attachments.length > 0) {
      const strip = document.createElement("button");
      strip.className = "ghost";
      strip.textContent = "Ohne Anhänge anhängen";
      strip.onclick = () => {
        prepared = prepareMail(mailData!, false);
        if (prepared.sizeBytes > MAX_BYTES) {
          // Body allein schon zu gross: Warnung aktualisieren, KEIN renderSizeWarning()
          // (das wuerde den wirkungslosen Button erneut anbieten).
          warn.textContent = `Auch ohne Anhänge ist die Mail ${(prepared.sizeBytes / 1024 / 1024).toFixed(1)} MB gross, Anhängen bleibt deaktiviert.`;
          warn.hidden = false;
        } else {
          // Erfolgszweig: Hinweis setzen, NICHT renderSizeWarning() aufrufen
          // (tooLarge() ist jetzt false und wuerde den Hinweis verstecken).
          warn.textContent = "Anhänge werden weggelassen.";
          warn.hidden = false;
        }
        rerender(); // Zeilen mit neuem tooLarge()-Zustand neu aufbauen
      };
      warn.appendChild(strip);
    }
    warn.hidden = false;
  } else {
    warn.hidden = true;
  }
  // "Neuer Task" bleibt aktiv: im CMI-Projekt geht nur die Notiz, die Groesse spielt dort keine Rolle.
}

function tooLarge(): boolean {
  return !!prepared && prepared.sizeBytes > MAX_BYTES;
}

function makeRow(task: TodoistTask): HTMLLIElement {
  const li = document.createElement("li");

  const btn = document.createElement("button");
  btn.className = "task-row";
  btn.disabled = tooLarge() && !isCmiTask(task);

  const dot = document.createElement("span");
  dot.className = "prio";
  dot.style.background = priorityColor(task.priority);
  btn.appendChild(dot);

  const main = document.createElement("span");
  main.className = "task-main";

  const content = document.createElement("span");
  content.className = "content";
  content.textContent = task.content;
  main.appendChild(content);

  const projectName = projectNames[task.project_id];
  if (projectName) {
    const proj = document.createElement("span");
    proj.className = "project";
    proj.textContent = projectName;
    main.appendChild(proj);
  }

  btn.appendChild(main);

  const state = document.createElement("span");
  state.className = "state";
  btn.appendChild(state);

  btn.onclick = () => attach(task, btn, state, li);

  const open = document.createElement("button");
  open.className = "row-open";
  open.title = "In Todoist öffnen";
  open.textContent = "↗"; // Pfeil nach oben rechts
  open.onclick = (e) => { e.stopPropagation(); openInTodoist(task.id); };

  li.appendChild(btn);
  li.appendChild(open);
  return li;
}

function renderSections(sections: Array<[string, TodoistTask[]]>, emptyText: string): void {
  const groups = $("task-groups");
  groups.innerHTML = "";
  const empty = $("empty");

  const total = sections.reduce((n, [, list]) => n + list.length, 0);
  if (total === 0) { empty.textContent = emptyText; empty.hidden = false; return; }
  empty.hidden = true;

  for (const [label, list] of sections) {
    if (list.length === 0) continue;
    const h = document.createElement("p");
    h.className = "group-label";
    h.textContent = label;
    groups.appendChild(h);
    const ul = document.createElement("ul");
    ul.className = "task-list";
    for (const task of list) ul.appendChild(makeRow(task));
    groups.appendChild(ul);
  }

  selectedIndex = 0;
  applySelection();
}

// Standardansicht (leeres Suchfeld): Vorschlaege zuoberst, dann Ueberfaellig/Heute.
// Vorgeschlagene Tasks tauchen nicht doppelt in den Datumsgruppen auf.
function renderDefaultView(): void {
  const kw = extractMailKeywords(prepared?.subject ?? "", prepared?.bodyText ?? "");
  const suggestions = suggestTasks(allTasks, kw);
  const suggestedIds = new Set(suggestions.map((t) => t.id));
  // Filter-Tasks als Hauptliste; bereits als Vorschlag gezeigte nicht doppeln.
  const filterList = ohnePrivat(cmiFilterTasks, projekte).filter((t) => !suggestedIds.has(t.id));
  renderSections(
    [["Vorschläge", suggestions], [FILTER_LABEL, filterList]],
    `Keine Tasks im Filter "${FILTER_LABEL}".`,
  );
}

// Rendert passend zum aktuellen Suchfeld-Inhalt. Fixt nebenbei: Tippen waehrend
// des Initial-Loads wird beim Load-Ende nicht mehr von der Standardansicht ueberschrieben.
function rerender(): void {
  const q = ($("search") as HTMLInputElement).value.trim();
  if (q) renderSections([["Treffer", filterTasks(allTasks, q, projectNames)]], "Keine Treffer.");
  else renderDefaultView();
}

// Titel des Todoist-Kommentars: mit Anthropic-Key eine Ein-Satz-KI-Zusammenfassung,
// sonst (oder bei jedem Fehler) der bisherige Betreff-Titel. Blockiert nie das Anhaengen.
async function resolveCommentTitle(): Promise<{ title: string; note: string }> {
  const fallback = prepared!.commentText;
  const aiKey = getAnthropicKey();
  if (!aiKey || !mailData) return { title: fallback, note: "" };
  try {
    return { title: await summarizeMail(aiKey, mailData, prepared!.bodyText), note: "" };
  } catch (e) {
    const msg = (e as Error).message;
    console.error("KI-Zusammenfassung fehlgeschlagen, Betreff als Titel verwendet.", e);
    return { title: fallback, note: `Zusammenfassung fehlgeschlagen (${msg}) - Betreff als Titel verwendet.` };
  }
}

function isCmiTask(task: TodoistTask): boolean {
  return brauchtNotiz(task.project_id, projekte);
}

// ---- CMI-Notiz (ISDS-661): Vorschau statt .eml ----

interface NotizBasis { personen: Person[]; antwort: NotizAntwort; hinweis: string; }
let notizBasis: Promise<NotizBasis> | null = null;

// KI-Aufruf einmal pro Mail; weitere CMI-Aufgaben derselben Mail nutzen das Ergebnis.
function ladeNotizBasis(): Promise<NotizBasis> {
  if (notizBasis) return notizBasis;
  const mail = mailData!;
  notizBasis = (async () => {
    const personen = personenDerMail(mail, parseKuerzelListe(getKuerzelListe()));
    const notfall: NotizAntwort = { extern: {}, inhalt: `Betreff «${mail.subject}».`, naechsterSchritt: "" };
    const key = getAnthropicKey();
    if (!key) return { personen, antwort: notfall, hinweis: "Ohne Anthropic-Key keine Zusammenfassung, bitte Text selbst ergänzen." };
    try {
      return { personen, antwort: await notizErstellen(key, mail, htmlToText(mail.htmlBody), personen), hinweis: "" };
    } catch (e) {
      console.error("CMI-Notiz: KI-Zusammenfassung fehlgeschlagen", e);
      return { personen, antwort: notfall, hinweis: `Zusammenfassung fehlgeschlagen (${(e as Error).message}), bitte Text selbst ergänzen.` };
    }
  })();
  return notizBasis;
}

function notizText(personen: Person[], antwort: NotizAntwort): string {
  const mail = mailData!;
  const l = (r: string) => personen.filter((p) => p.rolle === r).map((p) => labelFuer(p, antwort.extern));
  return buildNotiz({
    datum: formatMailDate(mail.date),
    von: l("von")[0] ?? "unbekannt",
    an: l("an"),
    cc: l("cc"),
    inhalt: antwort.inhalt,
    naechsterSchritt: antwort.naechsterSchritt,
    anhaenge: mail.attachmentCount ?? mail.attachments.length,
    link: outlookLink(mail.itemId ?? ""),
  });
}

function zeigeNotiz(an: boolean): void {
  $("notiz-section").hidden = !an;
  $("task-section").hidden = an;
}

// Prueft den Text: offene Kuerzel sperren das Anhaengen, Namen aus dem Mailkopf warnen nur.
function pruefeNotiz(personen: Person[]): void {
  const ta = $("notiz-text") as HTMLTextAreaElement;
  const box = $("notiz-kuerzel");
  box.innerHTML = "";
  const offen = offeneKuerzel(ta.value);
  for (const name of offen) {
    const person = personen.find((p) => (p.name || p.adresse) === name);
    const row = document.createElement("div");
    row.className = "kz-row";
    const label = document.createElement("span");
    label.textContent = `Kürzel fehlt: ${name}`;
    const input = document.createElement("input");
    input.placeholder = "XYZ";
    const ok = document.createElement("button");
    ok.type = "button";
    ok.textContent = "Übernehmen";
    ok.onclick = async () => {
      const k = input.value.trim();
      if (!/^[A-Za-z0-9]{2,4}$/.test(k)) { setStatus("Kürzel: 2 bis 4 Zeichen.", "err"); return; }
      ta.value = kuerzelEinsetzen(ta.value, name, k);
      if (person) {
        try {
          await setKuerzelListe(listeErgaenzen(getKuerzelListe(), person.adresse, k));
          person.kuerzel = k.toUpperCase();
        } catch (e) {
          setStatus(`Kürzel nicht gespeichert: ${(e as Error).message}`, "err", e);
        }
      }
      pruefeNotiz(personen);
    };
    input.onkeydown = (e) => { if ((e as KeyboardEvent).key === "Enter") { e.preventDefault(); ok.click(); } };
    row.append(label, input, ok);
    box.appendChild(row);
  }
  const namen = namensWarnung(ta.value, personen);
  const warn = $("notiz-warnung");
  warn.textContent = namen.length ? `Im Text steht noch ein Name: ${namen.join(", ")}. Bitte durch Kürzel oder Initialen ersetzen.` : "";
  warn.hidden = namen.length === 0;
  ($("notiz-ok") as HTMLButtonElement).disabled = offen.length > 0 || !ta.value.trim();
}

// Oeffnet die Vorschau; liefert die Kommentar-id nach dem Anhaengen, null bei Abbruch.
function notizVorschau(task: TodoistTask): Promise<string | null> {
  return new Promise((resolve) => {
    $("notiz-task").textContent = task.content;
    const ta = $("notiz-text") as HTMLTextAreaElement;
    const ok = $("notiz-ok") as HTMLButtonElement;
    const abbruch = $("notiz-abbruch") as HTMLButtonElement;
    ta.value = "Zusammenfassung wird erstellt...";
    ta.disabled = true;
    ok.disabled = true;
    $("notiz-kuerzel").innerHTML = "";
    $("notiz-warnung").hidden = true;
    zeigeNotiz(true);
    let personen: Person[] = [];
    abbruch.onclick = () => { zeigeNotiz(false); resolve(null); };
    ok.onclick = async () => {
      const token = getToken();
      if (!token) { zeigeNotiz(false); showTokenSection(); resolve(null); return; }
      ok.disabled = true;
      try {
        const id = await addTextComment(token, task.id, ta.value.trim());
        zeigeNotiz(false);
        resolve(id);
      } catch (e) {
        ok.disabled = false;
        setStatus(`Fehler: ${(e as Error).message}`, "err", e);
      }
    };
    ta.oninput = () => pruefeNotiz(personen);
    void ladeNotizBasis().then(({ personen: p, antwort, hinweis }) => {
      personen = p;
      ta.value = notizText(p, antwort);
      ta.disabled = false;
      setStatus(hinweis, "");
      pruefeNotiz(personen);
    });
  });
}

async function attachCmi(task: TodoistTask, btn: HTMLButtonElement, state: HTMLElement, li: HTMLElement): Promise<void> {
  if (busy || !mailData) return;
  const token = getToken();
  if (!token) { showTokenSection(); return; }
  busy = true;
  try {
    const commentId = await notizVorschau(task);
    if (commentId) {
      btn.disabled = true;
      state.className = "state ok";
      state.textContent = "✓";
      renderUndo(li, token, commentId, state, task.id);
      setStatus("Notiz abgelegt.", "ok");
    }
  } finally {
    busy = false;
  }
}

async function attach(task: TodoistTask, btn: HTMLButtonElement, state: HTMLElement, li: HTMLElement): Promise<void> {
  if (isCmiTask(task)) return attachCmi(task, btn, state, li);
  if (busy || tooLarge() || !prepared) return;
  const token = getToken();
  if (!token) { showTokenSection(); return; }
  busy = true;
  btn.disabled = true;
  state.className = "state busy";
  state.textContent = "...";
  try {
    const { title, note } = await resolveCommentTitle();
    const commentId = await attachPreparedToTask(token, task.id, prepared, title);
    state.className = "state ok";
    state.textContent = "✓"; // Haken
    renderUndo(li, token, commentId, state, task.id);
    setStatus(note, ""); // leer bei Erfolg; sonst neutraler Fallback-Hinweis (Anhaengen hat geklappt)
  } catch (e) {
    state.className = "state";
    state.textContent = "";
    btn.disabled = false;
    setStatus(`Fehler: ${(e as Error).message}`, "err", e);
  } finally {
    busy = false;
  }
}

function renderUndo(li: HTMLElement, token: string, commentId: string, state: HTMLElement, taskId: string): void {
  if (!commentId) return;
  const undo = document.createElement("button");
  undo.className = "undo";
  undo.textContent = "Rückgängig";
  undo.onclick = async () => {
    undo.disabled = true;
    try {
      await deleteComment(token, commentId);
      state.className = "state";
      state.textContent = "";
      undo.remove();
      setStatus("Kommentar entfernt.", "ok");
    } catch (e) {
      undo.disabled = false;
      setStatus(`Rückgängig fehlgeschlagen: ${(e as Error).message}`, "err", e);
    }
  };
  li.appendChild(undo);
  const openLink = document.createElement("button");
  openLink.className = "undo";
  openLink.textContent = "In Todoist öffnen";
  openLink.onclick = () => openInTodoist(taskId);
  li.appendChild(openLink);
  // Mobil fuellt das Pane den ganzen Bildschirm: Schliessen per Knopf statt Suchen nach dem X.
  const ui: any = Office.context.ui;
  if (mobile && ui && typeof ui.closeContainer === "function") {
    const done = document.createElement("button");
    done.className = "undo";
    done.textContent = "Fertig";
    done.onclick = () => ui.closeContainer();
    li.appendChild(done);
  }
}

async function loadTasks(token: string): Promise<void> {
  $("load-error").hidden = true;
  try {
    const [tasks] = await Promise.all([
      getAllTasks(token),
      loadProjects(token),
      loadFilterTasks(token), // nicht-fatal: bei Fehler bleibt der Filter leer
    ]);
    allTasks = tasks;
    rerender();
    if (filterIssue) setStatus(filterIssue, "");
  } catch (e) {
    if (isAuthError(e)) {
      setStatus(`Token ungültig: ${(e as Error).message}`, "err", e);
      showTokenSection();
    } else {
      console.error("Task-Load fehlgeschlagen", e);
      $("load-error-text").textContent = `Abruf fehlgeschlagen: ${(e as Error).message}`;
      $("load-error").hidden = false;
    }
  }
}

// Laedt die Tasks des gespeicherten Filters FILTER_NAME (Sync -> Query -> /tasks/filter).
// Nicht fatal: schlaegt es fehl, bleibt die Filter-Sektion leer (getAllTasks traegt die
// Auth-/Netzfehler bereits, daher hier nur loggen).
async function loadFilterTasks(token: string): Promise<void> {
  try {
    cmiFilterTasks = await getTasksByFilter(token, FILTER_QUERY);
    filterIssue = "";
  } catch (e) {
    cmiFilterTasks = [];
    filterIssue = `Filter "${FILTER_LABEL}" konnte nicht geladen werden: ${(e as Error).message}`;
    console.error(filterIssue, e);
  }
}

async function loadProjects(token: string): Promise<void> {
  try {
    const ps = await getProjects(token);
    projectNames = Object.fromEntries(ps.map((p) => [p.id, p.name]));
    projekte = Object.fromEntries(ps.map((p) => [p.id, { name: p.name, parent_id: p.parent_id ?? null }]));
  } catch (e) {
    console.error("Projekte konnten nicht geladen werden", e); // nicht fatal: Tasks ohne Projektlabel
  }
}

function wireSearch(): void {
  ($("search") as HTMLInputElement).addEventListener("input", () => {
    rerender();
  });

  ($("search") as HTMLInputElement).addEventListener("keydown", (e) => {
    const key = (e as KeyboardEvent).key;
    if (key === "ArrowDown" || key === "ArrowUp") {
      e.preventDefault();
      selectedIndex = moveSelection(selectedIndex, key === "ArrowDown" ? 1 : -1, visibleRows().length);
      applySelection();
      return;
    }
    if (key !== "Enter") return;
    const rows = visibleRows();
    const target = rows[selectedIndex] ?? rows[0];
    if (target && !target.disabled) target.click();
  });
}

function wireRetry(): void {
  ($("load-error-retry") as HTMLButtonElement).onclick = () => {
    const token = getToken();
    if (token) void loadTasks(token);
  };
}

let ntPriority = 1;
let ntChip: DueChip = "none";

function markActive(container: HTMLElement, active: HTMLElement): void {
  for (const el of Array.from(container.children)) el.classList.toggle("active", el === active);
}

function fillProjectSelect(): void {
  const sel = $("nt-project") as HTMLSelectElement;
  sel.innerHTML = "";
  const entries = Object.entries(projectNames);
  const inboxIdx = entries.findIndex(([, name]) => name === "Inbox" || name === "Eingang");
  if (inboxIdx > 0) entries.unshift(entries.splice(inboxIdx, 1)[0]);
  for (const [id, name] of entries) {
    const o = document.createElement("option");
    o.value = id;
    o.textContent = name;
    sel.appendChild(o);
  }
  if (sel.options.length === 0) {
    // Projekte (noch) nicht geladen: leerer value -> projectId null -> Todoist
    // legt in der Inbox an. So ist das Dropdown nie leer, Verhalten bleibt ehrlich.
    const fallback = document.createElement("option");
    fallback.value = "";
    fallback.textContent = "Inbox";
    sel.appendChild(fallback);
  }
}

function resetNewTaskForm(): void {
  ntPriority = 1;
  ntChip = "none";
  ($("nt-due-text") as HTMLInputElement).value = "";
  const prioDefault = $("nt-prio").querySelector<HTMLButtonElement>('button[data-p="1"]');
  if (prioDefault) markActive($("nt-prio"), prioDefault);
  const chipDefault = $("nt-chips").querySelector<HTMLButtonElement>('button[data-chip="none"]');
  if (chipDefault) markActive($("nt-chips"), chipDefault);
}

function wireNewTask(): void {
  const btn = $("new-task") as HTMLButtonElement;
  const form = $("new-task-form") as HTMLFormElement;
  btn.hidden = false;

  btn.onclick = async () => {
    if (!prepared) return;
    form.hidden = !form.hidden;
    if (!form.hidden) {
      ($("nt-title") as HTMLInputElement).value = prepared.subject || "";
      if (Object.keys(projectNames).length === 0) {
        const token = getToken();
        if (token) await loadProjects(token);
      }
      fillProjectSelect();
      resetNewTaskForm();
      ($("nt-title") as HTMLInputElement).focus();
    }
  };

  ($("nt-cancel") as HTMLButtonElement).onclick = () => { form.hidden = true; };

  for (const b of Array.from($("nt-prio").querySelectorAll<HTMLButtonElement>("button"))) {
    b.style.background = priorityColor(Number(b.dataset.p));
    b.onclick = () => { ntPriority = Number(b.dataset.p); markActive($("nt-prio"), b); };
  }
  for (const b of Array.from($("nt-chips").querySelectorAll<HTMLButtonElement>("button"))) {
    b.onclick = () => { ntChip = b.dataset.chip as DueChip; markActive($("nt-chips"), b); };
  }

  form.onsubmit = async (e) => {
    e.preventDefault();
    if (busy || !prepared) return;
    const ntCmi = brauchtNotiz(($("nt-project") as HTMLSelectElement).value || undefined, projekte);
    if (tooLarge() && !ntCmi) { setStatus("Mail zu gross für Todoist. Ausserhalb von «Privat» geht nur die Notiz.", "err"); return; }
    const token = getToken();
    if (!token) { showTokenSection(); return; }
    busy = true;
    ($("nt-create") as HTMLButtonElement).disabled = true;
    ($("nt-cancel") as HTMLButtonElement).disabled = true;
    setStatus("Erstelle Task...", "");
    try {
      const opts = buildNewTaskOptions({
        title: ($("nt-title") as HTMLInputElement).value,
        projectId: ($("nt-project") as HTMLSelectElement).value || null,
        priority: ntPriority,
        dueChip: ntChip,
        dueText: ($("nt-due-text") as HTMLInputElement).value,
        today: todayIso(new Date()),
      });
      const task = await createTask(token, opts);
      form.hidden = true;
      if (ntCmi) {
        const id = await notizVorschau(task);
        setStatus(id ? `Neuer Task "${task.content}" mit Notiz erstellt.` : `Neuer Task "${task.content}" erstellt, ohne Notiz.`, "ok");
      } else {
        await attachPreparedToTask(token, task.id, prepared);
        setStatus(`Neuer Task "${task.content}" mit Mail erstellt.`, "ok");
      }
      await loadTasks(token);
    } catch (e2) {
      setStatus(`Fehler beim Erstellen: ${(e2 as Error).message}`, "err", e2); // Formular bleibt offen, Eingaben bleiben
    } finally {
      busy = false;
      ($("nt-create") as HTMLButtonElement).disabled = false;
      ($("nt-cancel") as HTMLButtonElement).disabled = false;
    }
  };
}

async function start(): Promise<void> {
  const token = getToken();
  if (!token) { showTokenSection(); return; }
  showTaskSection();

  try {
    const { mail, prepared: p } = await readAndPrepareCurrentMail();
    mailData = mail;
    prepared = p;
    notizBasis = null;
    renderContextBar();
    renderSkippedHint();
    renderSizeWarning();
  } catch (e) {
    setStatus(`Mail konnte nicht gelesen werden: ${(e as Error).message}`, "err", e);
  }

  if (!searchWired) { wireSearch(); wireNewTask(); wireRetry(); searchWired = true; }
  // Mobil wuerde der Fokus sofort die Tastatur ueber die Vorschlaege legen.
  if (!mobile) ($("search") as HTMLInputElement).focus();
  await loadTasks(token);
}

function showSettings(): void {
  ($("token-input") as HTMLInputElement).value = getToken() ?? "";
  ($("anthropic-input") as HTMLInputElement).value = getAnthropicKey() ?? "";
  ($("kuerzel-input") as HTMLTextAreaElement).value = getKuerzelListe();
  showTokenSection();
}

Office.onReady(() => {
  mobile = isMobileHost(Office.context.mailbox?.diagnostics?.hostName);
  document.body.classList.toggle("mobile", mobile);
  ($("token-save") as HTMLButtonElement).onclick = async () => {
    const val = ($("token-input") as HTMLInputElement).value.trim();
    if (!val) { setStatus("Bitte Todoist-Token eingeben.", "err"); return; }
    const aiVal = ($("anthropic-input") as HTMLInputElement).value.trim();
    await setToken(val);
    await setAnthropicKey(aiVal); // leerer String schaltet die KI-Zusammenfassung aus
    await setKuerzelListe(($("kuerzel-input") as HTMLTextAreaElement).value.trim());
    notizBasis = null;
    void start();
  };
  ($("open-settings") as HTMLButtonElement).onclick = showSettings;
  void start();
});
