/*
 * Vorgangs-Prüfung beim Senden (Outlook „Smart Alerts“).
 *
 * Eine Mail an Empfänger außerhalb des Betriebs geht nur raus, wenn
 *   – im Betreff oder Text ein Vorgang genannt ist („VG 20260000“, „Vorgang Nr. 20260000“), oder
 *   – im Betreff eine Straße mit Hausnummer steht (Kunde und Adresse).
 * Den Kundennamen kann das Add-in nicht prüfen – es kennt die Kundenliste nicht.
 *
 * Das klassische Outlook für Windows führt diese Datei ohne Browser aus und
 * versteht nur älteres JavaScript: kein async/await, kein import, kein Lookbehind.
 */

var FASSUNG = "2026-12-07c";

/** schreibt in die Browser-Konsole (F12), ohne Mailinhalte – nur Ablauf und Fehler */
function protokoll(text) {
  try {
    if (typeof console !== "undefined" && console.log) console.log("[Vorgangs-Prüfung " + FASSUNG + "] " + text);
  } catch (e) {}
}
protokoll("Skript geladen");

var EINSTELLUNGEN = {
  // Mail-Domains des Betriebs, z. B. ["firma.de"]. Leer = die Domain des angemeldeten Postfachs.
  interneDomains: [],
  // Kennung des Knopfs „Vorgang eintragen“ aus der manifest.xml
  knopfId: "vorgangEintragenKnopf",
  // Testphase: technische Fehler des Add-ins als Hinweis anzeigen (sonst geht die Mail bei einem Fehler einfach raus)
  diagnose: true,
  // so lange wird höchstens auf Outlook gewartet
  wartezeitMs: 4000,
};

var VorgangsPruefung = (function () {
  // dieselbe Schreibweise, die das Flottenportal als sicheren Treffer wertet.
  // Nummer: Jahr + vier Ziffern (20260000), bei Reparaturen eine 1 davor (120260000)
  var VORGANG = /\b(?:VG|Vorgang)\s*(?:Nr\.?|Nummer)?\s*[:.]?\s*1?20\d{6}(?!\d)/i;
  // Kennwort im Betreff für Mails, die zu keinem Kunden gehören (Lieferanten, Behörden, Bewerber …)
  var KENNWORT = "[kein Vorgang]";
  var KEIN_VORGANG = /\[\s*kein\s+vorgang\s*\]/i;
  // Wort + Zahl (1–3 Stellen, wahlweise mit Buchstabe): „Hauptstr. 12“, „Am Markt 5a“
  var STRASSE = /([A-Za-zÄÖÜäöüß][A-Za-zÄÖÜäöüß\-]{2,}\.?) (\d{1,3}) ?([A-Za-z])?(?=$|[\s,;)\/\-–])/g;
  // Wörter, hinter denen eine Zahl keine Hausnummer ist
  var KEINE_STRASSE = [
    "angebot", "rechnung", "auftrag", "bestellung", "lieferschein", "position", "pos.", "seite", "woche",
    "termin", "version", "teil", "anlage", "tel.", "telefon", "fax", "uhr", "bis", "und", "oder", "von",
    "vom", "zum", "ende", "anfang", "mitte", "januar", "februar", "märz", "april", "mai", "juni", "juli",
    "august", "september", "oktober", "november", "dezember", "ca.", "circa", "etwa", "über", "unter",
    "nach", "vor", "seit", "für", "mit", "the", "nr.",
  ];
  // Wörter nach der Zahl, die sie zur Mengen- oder Zeitangabe machen
  var EINHEIT = /^\s*(?:uhr|stück|stk|tage?n?|wochen?|monate?n?|jahre?n?|mal|euro|prozent|meter|m²|qm|m2|mm|cm|kg|%|€)/i;

  function istVorgangGenannt(text) {
    return VORGANG.test(String(text || ""));
  }

  function hatStrasseMitHausnummer(betreff) {
    var text = String(betreff || "");
    STRASSE.lastIndex = 0;
    var treffer;
    while ((treffer = STRASSE.exec(text))) {
      var wort = treffer[1].toLowerCase();
      var rest = text.slice(treffer.index + treffer[0].length);
      if (KEINE_STRASSE.indexOf(wort) < 0 && !EINHEIT.test(rest)) return true;
    }
    return false;
  }

  function domainVon(adresse) {
    var s = String(adresse || "").toLowerCase();
    var i = s.lastIndexOf("@");
    return i < 0 ? "" : s.slice(i + 1).replace(/[>\s]+$/, "");
  }

  /** true, wenn mindestens ein Empfänger nicht zum Betrieb gehört */
  function gehtNachAussen(empfaenger, interneDomains) {
    for (var i = 0; i < empfaenger.length; i++) {
      var d = domainVon(empfaenger[i]);
      if (d && interneDomains.indexOf(d) < 0) return true;
    }
    return false;
  }

  /** Ergebnis der Prüfung: { ok, grund } */
  function pruefe(mail, interneDomains) {
    if (!gehtNachAussen(mail.empfaenger || [], interneDomains)) return { ok: true, grund: "intern" };
    if (istVorgangGenannt(mail.betreff) || istVorgangGenannt(mail.text)) return { ok: true, grund: "vorgang" };
    if (hatStrasseMitHausnummer(mail.betreff)) return { ok: true, grund: "adresse" };
    if (KEIN_VORGANG.test(String(mail.betreff || ""))) return { ok: true, grund: "kein-vorgang" };
    return { ok: false, grund: "fehlt" };
  }

  /** „20260000“ oder „VG 20260000“ → „VG 20260000“; sonst leer */
  function vorgangsKennung(eingabe) {
    var ziffern = String(eingabe || "").replace(/^\s*(?:VG|Vorgang)\s*(?:Nr\.?|Nummer)?\s*[:.]?\s*/i, "").trim();
    return /^1?20\d{6}$/.test(ziffern) ? "VG " + ziffern : "";
  }

  /** hängt die Angabe an den Betreff an (höchstens 255 Zeichen, nichts doppelt) */
  function betreffMit(betreff, angabe) {
    var b = String(betreff || "").trim();
    if (!angabe || b.toLowerCase().indexOf(angabe.toLowerCase()) >= 0) return b;
    var neu = b ? b + " – " + angabe : angabe;
    return neu.length > 255 ? neu.slice(0, 255) : neu;
  }

  return {
    istVorgangGenannt: istVorgangGenannt,
    hatStrasseMitHausnummer: hatStrasseMitHausnummer,
    domainVon: domainVon,
    gehtNachAussen: gehtNachAussen,
    pruefe: pruefe,
    vorgangsKennung: vorgangsKennung,
    betreffMit: betreffMit,
    kennwort: KENNWORT,
  };
})();

var HINWEIS =
  "Diese Mail geht an einen Empfänger außerhalb des Betriebs, nennt aber keinen Vorgang. " +
  "Bitte die Vorgangsnummer in den Betreff schreiben (z. B. „VG 20260000“) – " +
  "oder, wenn es noch keinen Vorgang gibt, Kundenname und Adresse mit Hausnummer. " +
  "Gehört die Mail zu keinem Kunden, „[kein Vorgang]“ in den Betreff schreiben.";

function interneDomains() {
  if (EINSTELLUNGEN.interneDomains.length) return EINSTELLUNGEN.interneDomains;
  var eigene = VorgangsPruefung.domainVon(Office.context.mailbox.userProfile.emailAddress);
  return eigene ? [eigene] : [];
}

function adressen(liste) {
  var aus = [];
  for (var i = 0; i < (liste || []).length; i++) aus.push(liste[i].emailAddress);
  return aus;
}

/** wird von Outlook beim Klick auf „Senden“ aufgerufen */
function vorSendenPruefen(ereignis) {
  var erledigt = false;
  var uhr = null;
  var offen = ["an", "cc", "bcc", "betreff", "text"];
  var werte = { an: [], cc: [], bcc: [], betreff: "", text: "" };

  // antwortet Outlook genau einmal; nimmt Outlook die Zusatzangaben nicht an, dann ohne sie
  var beende = function (antwort) {
    if (erledigt) return;
    erledigt = true;
    protokoll("Antwort an Outlook: " + (antwort.allowEvent ? "senden" : "anhalten"));
    if (uhr !== null) clearTimeout(uhr);
    try {
      ereignis.completed(antwort);
    } catch (fehler) {
      ereignis.completed(antwort.allowEvent ? { allowEvent: true } : { allowEvent: false, errorMessage: antwort.errorMessage });
    }
  };

  // ein Fehler im Add-in darf das Senden nicht verhindern – außer in der Testphase, da wird er angezeigt
  var stoerung = function (text) {
    protokoll("Fehler: " + text);
    if (EINSTELLUNGEN.diagnose) beende({ allowEvent: false, errorMessage: "Vorgangs-Prüfung, technischer Fehler: " + text });
    else beende({ allowEvent: true });
  };

  var entscheide = function () {
    var ergebnis = VorgangsPruefung.pruefe(
      { empfaenger: adressen(werte.an).concat(adressen(werte.cc), adressen(werte.bcc)), betreff: werte.betreff, text: werte.text },
      interneDomains()
    );
    protokoll("Ergebnis: " + ergebnis.grund);
    if (ergebnis.ok) return beende({ allowEvent: true });
    beende({
      allowEvent: false,
      errorMessage: HINWEIS,
      // ab Outlook-Stand „Mailbox 1.14“: Knopf öffnet das Seitenfenster zum Eintragen
      cancelLabel: "Vorgang eintragen",
      commandId: EINSTELLUNGEN.knopfId,
      contextData: JSON.stringify({ grund: ergebnis.grund }),
    });
  };

  // liest ein Feld der Mail; schlägt das fehl, bleibt der leere Ausgangswert
  var hole = function (name, feld, art) {
    var fertig = function (ergebnis) {
      try {
        if (ergebnis && ergebnis.status === Office.AsyncResultStatus.Succeeded && ergebnis.value) werte[name] = ergebnis.value;
        protokoll("gelesen: " + name + (ergebnis && ergebnis.status === Office.AsyncResultStatus.Succeeded ? "" : " (fehlgeschlagen)"));
        var i = offen.indexOf(name);
        if (i >= 0) offen.splice(i, 1);
        if (!offen.length && !erledigt) entscheide();
      } catch (fehler) {
        stoerung(String((fehler && fehler.message) || fehler));
      }
    };
    if (!feld) return fertig(null);
    if (art) feld.getAsync(art, fertig);
    else feld.getAsync(fertig);
  };

  protokoll("Senden geklickt, Prüfung beginnt");
  try {
    // Outlook wartet sonst mit „dauert länger als erwartet“, wenn eine Abfrage nie antwortet
    if (typeof setTimeout === "function") {
      uhr = setTimeout(function () {
        stoerung("keine Antwort von Outlook auf: " + offen.join(", "));
      }, EINSTELLUNGEN.wartezeitMs);
    }
    var mail = Office.context.mailbox.item;
    hole("an", mail.to);
    hole("cc", mail.cc);
    hole("bcc", mail.bcc);
    hole("betreff", mail.subject);
    hole("text", mail.body, Office.CoercionType.Text);
  } catch (fehler) {
    stoerung(String((fehler && fehler.message) || fehler));
  }
}

if (typeof Office !== "undefined" && Office.actions) {
  Office.actions.associate("vorSendenPruefen", vorSendenPruefen);
  protokoll("bei Outlook angemeldet");
} else {
  protokoll("Office.actions fehlt – Prüfung nicht angemeldet");
}
