// CMI-Notiz statt .eml (ISDS-661, ab 13.11.2026): Fuer Aufgaben in den CMI-Projekten
// legt das Add-in nur einen Text-Kommentar ab. Datum, Personen als Kuerzel (CMI) bzw.
// Initialen plus Organisation (extern), Inhalt in eigenen Worten, naechster Schritt,
// Zahl der Anhaenge und ein Link auf die Mail in Outlook. Keine Mailadressen, keine
// Zitate, keine Anhaenge. Die Kuerzelliste liegt in den roamingSettings, nicht im
// (oeffentlichen) Repo.
import { MailData } from "./emlBuilder";
import { callAnthropic, SummaryError } from "./summarize";

export type Rolle = "von" | "an" | "cc";
export interface Person { rolle: Rolle; name: string; adresse: string; cmi: boolean; kuerzel: string | null; }
export interface NotizAntwort { extern: Record<string, string>; inhalt: string; naechsterSchritt: string; }
export interface NotizTeile {
  datum: string; von: string; an: string[]; cc: string[];
  inhalt: string; naechsterSchritt: string; anhaenge: number; link: string;
}

const NOTIZ_MAX_TOKENS = 600;

export interface ProjektInfo { name: string; parent_id?: string | null; }

// Seit 30.11.2026: Die Notiz ist der Standard fuer ALLE Projekte. Eine .eml gibt es nur,
// wenn das Projekt selbst oder ein Elternprojekt «Privat» im Namen traegt. Vorher galt
// «Projektname enthaelt CMI», das griff bei Kolleg:innen mit anders benannten Projekten
// nicht, und die ganze Mail landete in Todoist. Unbekannt oder Fehler: Notiz (sicher).
export function brauchtNotiz(projectId: string | undefined, projekte: Record<string, ProjektInfo>): boolean {
  const gesehen = new Set<string>();
  let id = projectId;
  while (id && projekte[id] && !gesehen.has(id)) {
    if (/(^|[^\p{L}\p{N}_])privat/iu.test(projekte[id].name)) return false;
    gesehen.add(id);
    id = projekte[id].parent_id ?? undefined;
  }
  return true;
}

// Standardansicht «Heute fällig»: Aufgaben aus Projekten unter «Privat» ausblenden.
export function ohnePrivat<T extends { project_id: string }>(tasks: T[], projekte: Record<string, ProjektInfo>): T[] {
  return tasks.filter((t) => brauchtNotiz(t.project_id, projekte));
}

function lokalTeil(adresse: string): string {
  return adresse.trim().toLowerCase().replace(/@.*$/, "");
}

// Eine Zeile pro Person: "vorname.nachname KUERZEL" (auch "=" oder ":" als Trenner,
// ganze Adresse erlaubt). Zeilen mit # sind Kommentare.
export function parseKuerzelListe(text: string): Map<string, string> {
  const m = new Map<string, string>();
  for (const roh of (text || "").split(/\r?\n/)) {
    const z = roh.trim();
    if (!z || z.startsWith("#")) continue;
    const teile = z.split(/\s*[=:]\s*|\s+/).filter(Boolean);
    if (teile.length < 2) continue;
    m.set(lokalTeil(teile[0]), teile[teile.length - 1].toUpperCase());
  }
  return m;
}

export function listeErgaenzen(text: string, adresse: string, kuerzel: string): string {
  const zeile = `${lokalTeil(adresse)} ${kuerzel.trim().toUpperCase()}`;
  const t = (text || "").trim();
  return t ? `${t}\n${zeile}` : zeile;
}

export function adresseVon(fmt: string): string {
  const m = fmt.match(/<([^>]*)>\s*$/);
  return (m ? m[1] : fmt).trim().toLowerCase();
}

export function nameVon(fmt: string): string {
  const m = fmt.match(/^(.*?)\s*<[^>]*>\s*$/);
  return m ? m[1].replace(/^"|"$/g, "").trim() : "";
}

export function isCmiAdresse(adresse: string): boolean {
  return /@cmi(ag)?\.ch$/i.test(adresse.trim());
}

export function initialen(name: string): string {
  let n = (name || "").trim();
  const komma = n.match(/^([^,]+),\s*(.+)$/);
  if (komma) n = `${komma[2]} ${komma[1]}`;
  return n.split(/\s+/).filter(Boolean).map((w) => `${w[0].toUpperCase()}.`).join(" ");
}

export function personenDerMail(mail: MailData, liste: Map<string, string>): Person[] {
  const eintraege: Array<[Rolle, string]> = [
    ...(mail.from ? [["von", mail.from] as [Rolle, string]] : []),
    ...mail.to.map((x) => ["an", x] as [Rolle, string]),
    ...mail.cc.map((x) => ["cc", x] as [Rolle, string]),
  ];
  return eintraege.map(([rolle, fmt]) => {
    const adresse = adresseVon(fmt);
    const cmi = isCmiAdresse(adresse);
    return { rolle, name: nameVon(fmt), adresse, cmi, kuerzel: cmi ? liste.get(lokalTeil(adresse)) ?? null : null };
  });
}

export function buildNotizPrompt(mail: MailData, bodyText: string, personen: Person[]): string {
  const bekannt = personen.filter((p) => p.kuerzel).map((p) => `${p.name || p.adresse} = ${p.kuerzel}`);
  const extern = personen.filter((p) => !p.cmi).map((p) => `${p.name || "(ohne Name)"} <${p.adresse}>`);
  return [
    "Du schreibst eine kurze Notiz zu einer E-Mail für eine Todoist-Aufgabe der CMI AG.",
    "Regeln: Keine Namen von Personen, keine Mailadressen, keine Telefonnummern, keine Zitate aus der Mail, eigene Worte.",
    "CMI-Mitarbeitende nur mit ihrem Kürzel aus der Liste unten, nicht aufgeführte CMI-Personen als Initialen.",
    "Externe Personen als Initialen plus Organisation, z.B. «P. M. (Gemeinde Weggis)». Kunden heissen nach Gemeinde, Kanton oder Organisation.",
    "Deutsch, Schweizer ss statt ß, echte Umlaute, keine Gedankenstriche, sachlich.",
    "",
    "Gib NUR JSON zurück, ohne Vorspann:",
    '{"extern": {"<adresse>": "Initialen (Organisation)"}, "inhalt": "2 bis 3 Sätze: worum es geht und was entschieden, zugesagt oder verlangt wird", "naechster_schritt": "wer (Kürzel) tut was als Nächstes, leer wenn nichts"}',
    '"extern" enthält jede externe Adresse aus der Liste unten, die Organisation leitest du aus Signatur oder Domain ab.',
    "",
    "Bekannte Kürzel:",
    ...(bekannt.length ? bekannt : ["(keine)"]),
    "",
    "Externe im Mailkopf:",
    ...(extern.length ? extern : ["(keine)"]),
    "",
    `Betreff: ${mail.subject}`,
    "",
    "Inhalt:",
    bodyText.slice(0, 6000),
  ].join("\n");
}

export function parseNotizAntwort(json: unknown): NotizAntwort {
  const j = json as { content?: Array<{ type?: string; text?: string }>; stop_reason?: string };
  if (j && j.stop_reason === "refusal") throw new SummaryError("Anthropic hat die Anfrage abgelehnt (refusal).");
  const block = j && Array.isArray(j.content) ? j.content.find((b) => b.type === "text" && typeof b.text === "string") : undefined;
  const text = (block?.text ?? "").trim();
  const a = text.indexOf("{");
  const b = text.lastIndexOf("}");
  if (a < 0 || b <= a) throw new SummaryError("Antwort enthielt kein JSON.");
  let roh: any;
  try {
    roh = JSON.parse(text.slice(a, b + 1));
  } catch (e) {
    throw new SummaryError(`Antwort war kein gültiges JSON: ${(e as Error).message}`);
  }
  const inhalt = typeof roh?.inhalt === "string" ? roh.inhalt.trim() : "";
  if (!inhalt) throw new SummaryError("Leere Zusammenfassung erhalten.");
  const extern: Record<string, string> = {};
  if (roh.extern && typeof roh.extern === "object") {
    for (const [k, v] of Object.entries(roh.extern)) if (typeof v === "string" && v.trim()) extern[k.toLowerCase()] = v.trim();
  }
  const naechsterSchritt = typeof roh.naechster_schritt === "string" ? roh.naechster_schritt.trim() : "";
  return { extern, inhalt, naechsterSchritt };
}

export async function notizErstellen(key: string, mail: MailData, bodyText: string, personen: Person[]): Promise<NotizAntwort> {
  return parseNotizAntwort(await callAnthropic(key, buildNotizPrompt(mail, bodyText, personen), NOTIZ_MAX_TOKENS));
}

export function labelFuer(p: Person, extern: Record<string, string>): string {
  if (p.cmi) return p.kuerzel ?? `[? ${p.name || p.adresse}]`;
  if (extern[p.adresse]) return extern[p.adresse];
  const domain = p.adresse.split("@")[1] || "";
  const ini = initialen(p.name);
  return ini ? `${ini} (${domain})` : domain;
}

function kurzListe(xs: string[]): string {
  const u = Array.from(new Set(xs));
  if (u.length > 5) return `${u.slice(0, 4).join(", ")} und ${u.length - 4} weitere`;
  return u.join(", ");
}

export function buildNotiz(t: NotizTeile): string {
  let kopf = `Mail ${t.datum}, ${t.von}`;
  if (t.an.length) kopf += ` an ${kurzListe(t.an)}`;
  if (t.cc.length) kopf += `, cc ${kurzListe(t.cc)}`;
  let zeile = `${kopf}: ${t.inhalt.trim()}`;
  if (t.naechsterSchritt.trim()) zeile += ` Nächster Schritt: ${t.naechsterSchritt.trim()}`;
  const zeilen = [zeile];
  if (t.anhaenge > 0) zeilen.push(t.anhaenge === 1 ? "1 Anhang in der Mail." : `${t.anhaenge} Anhänge in der Mail.`);
  if (t.link) zeilen.push(`[In Outlook öffnen](${t.link})`);
  return zeilen.join("\n");
}

// Graph-webLink-Format mit der EWS-ItemID aus Office.js. Bricht, wenn die Mail in einen
// anderen Ordner verschoben wird (ItemID aendert sich); Datum und Absender stehen darum
// immer im Text.
export function outlookLink(itemId: string): string {
  if (!itemId) return "";
  return `https://outlook.office.com/owa/?ItemID=${encodeURIComponent(itemId)}&exvsurl=1&viewmodel=ReadMessageItem`;
}

const MARKER = /\[\? ([^\]]+)\]/g;

export function offeneKuerzel(text: string): string[] {
  return Array.from(new Set(Array.from(text.matchAll(MARKER), (m) => m[1])));
}

export function kuerzelEinsetzen(text: string, name: string, kuerzel: string): string {
  return text.split(`[? ${name}]`).join(kuerzel.trim().toUpperCase());
}

// Vor- und Nachnamen der Personen im Mailkopf, die trotz Anweisung im Text stehen.
export function namensWarnung(text: string, personen: Person[]): string[] {
  const ohneMarker = text.replace(MARKER, " ");
  const treffer: string[] = [];
  for (const p of personen) {
    for (const teil of p.name.split(/[\s,]+/)) {
      const w = teil.replace(/[^\p{L}'-]/gu, "");
      if (w.length < 3 || treffer.includes(w)) continue;
      const esc = w.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
      if (new RegExp(`(?<!\\p{L})${esc}(?!\\p{L})`, "u").test(ohneMarker)) treffer.push(w);
    }
  }
  return treffer;
}
