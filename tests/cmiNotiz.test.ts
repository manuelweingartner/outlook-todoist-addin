import {
  brauchtNotiz, ohnePrivat, parseKuerzelListe, adresseVon, nameVon, isCmiAdresse, initialen, personenDerMail,
  buildNotizPrompt, parseNotizAntwort, labelFuer, buildNotiz, outlookLink, offeneKuerzel,
  namensWarnung, kuerzelEinsetzen, listeErgaenzen,
} from "../src/lib/cmiNotiz";
import { MailData } from "../src/lib/emlBuilder";

const liste = parseKuerzelListe(`
# Kommentar
hans.beispiel HBE
anna.probe = APR
max.test: MTE
`);

const mail: MailData = {
  subject: "Termine Projekt X",
  from: "Petra Muster <petra.muster@beispiel-gemeinde.ch>",
  to: ["Beispiel Hans <hans.beispiel@cmi.ch>"],
  cc: ["Anna Probe <anna.probe@cmiag.ch>", "Neu Nora <nora.neu@cmi.ch>"],
  date: "Thu, 12 Nov 2026 09:00:00 GMT",
  htmlBody: "<p>x</p>",
  attachments: [],
  skippedAttachments: [],
  itemId: "AAMk/abc+def=",
  attachmentCount: 2,
};

describe("brauchtNotiz (alles Notiz, ausser unter «Privat»)", () => {
  const projekte = {
    root: { name: "🌞 Privat", parent_id: null },
    zuhause: { name: "🏡 Zuhause", parent_id: "root" },
    auto: { name: "Auto", parent_id: "zuhause" },
    privat2: { name: "Privates", parent_id: null },
    cmi: { name: "🚀 CMI - Neue Märkte", parent_id: null },
    kunden: { name: "Kunden", parent_id: null },
    inbox: { name: "Inbox" },
    schleife: { name: "A", parent_id: "schleife2" },
    schleife2: { name: "B", parent_id: "schleife" },
  };
  test("Projekte unter «Privat» (auch tief verschachtelt) bekommen die .eml", () => {
    expect(brauchtNotiz("root", projekte)).toBe(false);
    expect(brauchtNotiz("auto", projekte)).toBe(false);
    expect(brauchtNotiz("privat2", projekte)).toBe(false);
  });
  test("alle anderen Projekte bekommen die Notiz, auch ohne «CMI» im Namen", () => {
    expect(brauchtNotiz("cmi", projekte)).toBe(true);
    expect(brauchtNotiz("kunden", projekte)).toBe(true);
    expect(brauchtNotiz("inbox", projekte)).toBe(true);
  });
  test("ohnePrivat blendet Aufgaben unter «Privat» aus, den Rest nicht", () => {
    const tasks = [{ id: "1", project_id: "auto" }, { id: "2", project_id: "kunden" }, { id: "3", project_id: "inbox" }];
    expect(ohnePrivat(tasks, projekte).map((t) => t.id)).toEqual(["2", "3"]);
  });
  test("unbekanntes Projekt oder Elternschleife: sicher die Notiz", () => {
    expect(brauchtNotiz("gibtsnicht", projekte)).toBe(true);
    expect(brauchtNotiz(undefined, projekte)).toBe(true);
    expect(brauchtNotiz("schleife", projekte)).toBe(true);
  });
});

describe("parseKuerzelListe", () => {
  test("liest Leerzeichen, = und : als Trenner, ignoriert Kommentare, Kürzel gross", () => {
    expect(liste.get("hans.beispiel")).toBe("HBE");
    expect(liste.get("anna.probe")).toBe("APR");
    expect(liste.get("max.test")).toBe("MTE");
    expect(liste.size).toBe(3);
  });
  test("ganze Adresse wird auf den Teil vor dem @ reduziert, Kürzel in Grossbuchstaben", () => {
    expect(parseKuerzelListe("Hans.Beispiel@cmi.ch hbe").get("hans.beispiel")).toBe("HBE");
  });
});

describe("Adressen und Namen", () => {
  test("adresseVon und nameVon", () => {
    expect(adresseVon("Beispiel Hans <Hans.Beispiel@cmi.ch>")).toBe("hans.beispiel@cmi.ch");
    expect(adresseVon("a@b.ch")).toBe("a@b.ch");
    expect(nameVon("Beispiel Hans <hans.beispiel@cmi.ch>")).toBe("Beispiel Hans");
    expect(nameVon("a@b.ch")).toBe("");
  });
  test("isCmiAdresse kennt cmi.ch und cmiag.ch", () => {
    expect(isCmiAdresse("x.y@cmi.ch")).toBe(true);
    expect(isCmiAdresse("x.y@CMIAG.CH")).toBe(true);
    expect(isCmiAdresse("x.y@lu.ch")).toBe(false);
  });
  test("initialen", () => {
    expect(initialen("Peter Muster")).toBe("P. M.");
    expect(initialen("Muster, Peter")).toBe("P. M.");
    expect(initialen("Paolo De Luca")).toBe("P. D. L.");
    expect(initialen("")).toBe("");
  });
});

describe("personenDerMail", () => {
  test("ordnet Rolle, CMI und Kürzel zu", () => {
    const p = personenDerMail(mail, liste);
    expect(p.map((x) => [x.rolle, x.cmi, x.kuerzel])).toEqual([
      ["von", false, null],
      ["an", true, "HBE"],
      ["cc", true, "APR"],
      ["cc", true, null],
    ]);
  });
});

describe("buildNotizPrompt", () => {
  const p = buildNotizPrompt(mail, "Keiner der Termine passt.", personenDerMail(mail, liste));
  test("gibt bekannte Kürzel und den Inhalt mit, verlangt JSON", () => {
    expect(p).toContain("Beispiel Hans = HBE");
    expect(p).toContain("Keiner der Termine passt.");
    expect(p).toContain("petra.muster@beispiel-gemeinde.ch");
    expect(p).toContain("JSON");
  });
  test("verbietet Namen, Adressen und Zitate", () => {
    expect(p.toLowerCase()).toContain("keine namen");
    expect(p.toLowerCase()).toContain("keine zitate");
  });
});

describe("parseNotizAntwort", () => {
  const ok = { extern: { "petra.muster@beispiel-gemeinde.ch": "P. M. (Gemeinde Musterdorf)" }, inhalt: "Kein Termin passt.", naechster_schritt: "HBE ruft an." };
  test("liest JSON, auch in Codeblock", () => {
    const r = parseNotizAntwort({ content: [{ type: "text", text: "```json\n" + JSON.stringify(ok) + "\n```" }] });
    expect(r.inhalt).toBe("Kein Termin passt.");
    expect(r.naechsterSchritt).toBe("HBE ruft an.");
    expect(r.extern["petra.muster@beispiel-gemeinde.ch"]).toBe("P. M. (Gemeinde Musterdorf)");
  });
  test("wirft bei Refusal und bei kaputtem JSON", () => {
    expect(() => parseNotizAntwort({ stop_reason: "refusal", content: [] })).toThrow();
    expect(() => parseNotizAntwort({ content: [{ type: "text", text: "kein json" }] })).toThrow();
  });
});

describe("labelFuer", () => {
  const p = personenDerMail(mail, liste);
  test("CMI bekannt = Kürzel, CMI unbekannt = Marker, extern = KI-Label oder Initialen", () => {
    expect(labelFuer(p[1], {})).toBe("HBE");
    expect(labelFuer(p[3], {})).toBe("[? Neu Nora]");
    expect(labelFuer(p[0], { "petra.muster@beispiel-gemeinde.ch": "P. M. (Gemeinde Musterdorf)" })).toBe("P. M. (Gemeinde Musterdorf)");
    expect(labelFuer(p[0], {})).toBe("P. M. (beispiel-gemeinde.ch)");
  });
});

describe("buildNotiz", () => {
  test("Kopfzeile, Inhalt, nächster Schritt, Anhänge, Link", () => {
    const t = buildNotiz({
      datum: "12.11.2026", von: "P. M. (Gemeinde Musterdorf)", an: ["HBE"], cc: ["APR"],
      inhalt: "Kein Termin passt.", naechsterSchritt: "HBE ruft an.", anhaenge: 2, link: "https://x",
    });
    expect(t).toBe(
      "Mail 12.11.2026, P. M. (Gemeinde Musterdorf) an HBE, cc APR: Kein Termin passt. Nächster Schritt: HBE ruft an.\n" +
      "2 Anhänge in der Mail.\n[In Outlook öffnen](https://x)",
    );
  });
  test("ohne cc, ohne nächsten Schritt, ohne Anhänge, ohne Link; viele Empfänger gekürzt", () => {
    const t = buildNotiz({ datum: "01.01.2026", von: "APR", an: ["A", "B", "C", "D", "E", "F"], cc: [], inhalt: "X.", naechsterSchritt: "", anhaenge: 0, link: "" });
    expect(t).toBe("Mail 01.01.2026, APR an A, B, C, D und 2 weitere: X.");
  });
  test("ein Anhang im Singular", () => {
    expect(buildNotiz({ datum: "d", von: "v", an: [], cc: [], inhalt: "i", naechsterSchritt: "", anhaenge: 1, link: "" }))
      .toContain("1 Anhang in der Mail.");
  });
});

describe("outlookLink", () => {
  test("OWA-Link mit kodierter ItemID", () => {
    expect(outlookLink("AAMk/abc+def=")).toBe(
      "https://outlook.office.com/owa/?ItemID=AAMk%2Fabc%2Bdef%3D&exvsurl=1&viewmodel=ReadMessageItem",
    );
    expect(outlookLink("")).toBe("");
  });
});

describe("offeneKuerzel, kuerzelEinsetzen, listeErgaenzen", () => {
  test("findet Marker und ersetzt sie", () => {
    const t = "Mail, APR an [? Neu Nora], cc [? Neu Nora]: x";
    expect(offeneKuerzel(t)).toEqual(["Neu Nora"]);
    expect(kuerzelEinsetzen(t, "Neu Nora", "NNE")).toBe("Mail, APR an NNE, cc NNE: x");
  });
  test("listeErgaenzen hängt eine Zeile an", () => {
    expect(listeErgaenzen("a.b AB", "nora.neu@cmi.ch", "nne")).toBe("a.b AB\nnora.neu NNE");
    expect(listeErgaenzen("", "nora.neu@cmi.ch", "NNE")).toBe("nora.neu NNE");
  });
});

describe("namensWarnung", () => {
  test("meldet Vor- oder Nachnamen aus dem Mailkopf im Text", () => {
    const p = personenDerMail(mail, liste);
    expect(namensWarnung("P. M. (Gemeinde Musterdorf) schreibt an Hans.", p)).toEqual(["Hans"]);
    expect(namensWarnung("Muster meldet sich.", p)).toEqual(["Muster"]);
    expect(namensWarnung("Kein Name drin, HBE.", p)).toEqual([]);
  });
  test("ignoriert Namen im offenen Marker", () => {
    const p = personenDerMail(mail, liste);
    expect(namensWarnung("an [? Neu Nora]", p)).toEqual([]);
  });
});
