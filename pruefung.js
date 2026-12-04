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

var EINSTELLUNGEN = {
  // Mail-Domains des Betriebs, z. B. ["firma.de"]. Leer = die Domain des angemeldeten Postfachs.
  interneDomains: [],
  // Kennung des Knopfs „Vorgang eintragen“ aus der manifest.xml
  knopfId: "vorgangEintragenKnopf",
};

var VorgangsPruefung = (function () {
  // dieselbe Schreibweise, die das Flottenportal als sicheren Treffer wertet
  var VORGANG = /\b(?:VG|Vorgang)\s*(?:Nr\.?|Nummer)?\s*[:.]?\s*\d{6,}/i;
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
    return { ok: false, grund: "fehlt" };
  }

  /** „20260000“ oder „VG 20260000“ → „VG 20260000“; sonst leer */
  function vorgangsKennung(eingabe) {
    var ziffern = String(eingabe || "").replace(/^\s*(?:VG|Vorgang)\s*(?:Nr\.?|Nummer)?\s*[:.]?\s*/i, "").trim();
    return /^\d{6,}$/.test(ziffern) ? "VG " + ziffern : "";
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
  };
})();

var HINWEIS =
  "Diese Mail geht an einen Empfänger außerhalb des Betriebs, nennt aber keinen Vorgang. " +
  "Bitte die Vorgangsnummer in den Betreff schreiben (z. B. „VG 20260000“) – " +
  "oder, wenn es noch keinen Vorgang gibt, Kundenname und Adresse mit Hausnummer.";

function interneDomains() {
  if (EINSTELLUNGEN.interneDomains.length) return EINSTELLUNGEN.interneDomains;
  var eigene = VorgangsPruefung.domainVon(Office.context.mailbox.userProfile.emailAddress);
  return eigene ? [eigene] : [];
}

/** liest ein Feld der Mail; bei einem Fehler wird mit dem Ersatzwert weitergemacht */
function lies(feld, ersatz, weiter, art) {
  var fertig = function (ergebnis) {
    weiter(ergebnis.status === Office.AsyncResultStatus.Succeeded ? ergebnis.value : ersatz);
  };
  if (!feld) return weiter(ersatz);
  if (art) feld.getAsync(art, fertig);
  else feld.getAsync(fertig);
}

function adressen(liste) {
  var aus = [];
  for (var i = 0; i < (liste || []).length; i++) aus.push(liste[i].emailAddress);
  return aus;
}

/** wird von Outlook beim Klick auf „Senden“ aufgerufen */
function vorSendenPruefen(ereignis) {
  try {
    var mail = Office.context.mailbox.item;
    lies(mail.to, [], function (an) {
      lies(mail.cc, [], function (cc) {
        lies(mail.bcc, [], function (bcc) {
          lies(mail.subject, "", function (betreff) {
            lies(mail.body, "", function (text) {
              var ergebnis = VorgangsPruefung.pruefe(
                { empfaenger: adressen(an).concat(adressen(cc), adressen(bcc)), betreff: betreff, text: text },
                interneDomains(),
              );
              if (ergebnis.ok) return ereignis.completed({ allowEvent: true });
              ereignis.completed({
                allowEvent: false,
                errorMessage: HINWEIS,
                // ab Outlook-Stand „Mailbox 1.14“: Knopf öffnet das Seitenfenster zum Eintragen
                cancelLabel: "Vorgang eintragen",
                commandId: EINSTELLUNGEN.knopfId,
              });
            }, Office.CoercionType.Text);
          });
        });
      });
    });
  } catch (fehler) {
    // ein Fehler im Add-in darf nie das Senden verhindern
    ereignis.completed({ allowEvent: true });
  }
}

if (typeof Office !== "undefined" && Office.actions) {
  Office.actions.associate("vorSendenPruefen", vorSendenPruefen);
}
