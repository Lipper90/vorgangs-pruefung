/* Seitenfenster „Vorgang eintragen“: hängt Vorgangsnummer oder Kunde + Adresse an den Betreff an. */

Office.onReady(function () {
  var feld = function (id) {
    return document.getElementById(id);
  };
  var melde = function (text, gut) {
    var m = feld("meldung");
    m.textContent = text;
    m.className = gut ? "gut" : "schlecht";
  };

  /** liest den Betreff, hängt die Angabe an und schreibt ihn zurück */
  var inDenBetreff = function (angabe) {
    var betreff = Office.context.mailbox.item.subject;
    betreff.getAsync(function (gelesen) {
      if (gelesen.status !== Office.AsyncResultStatus.Succeeded) return melde("Der Betreff ließ sich nicht lesen.", false);
      var neu = VorgangsPruefung.betreffMit(gelesen.value, angabe);
      if (neu === String(gelesen.value || "").trim()) return melde("Steht schon im Betreff.", true);
      betreff.setAsync(neu, function (geschrieben) {
        if (geschrieben.status !== Office.AsyncResultStatus.Succeeded) return melde("Der Betreff ließ sich nicht ändern.", false);
        melde("Eingetragen. Die Mail kann jetzt gesendet werden.", true);
      });
    });
  };

  feld("nummerKnopf").onclick = function () {
    var kennung = VorgangsPruefung.vorgangsKennung(feld("nummer").value);
    if (!kennung) return melde("Die Vorgangsnummer hat 8 Ziffern und beginnt mit dem Jahr (z. B. 20260000), bei Reparaturen steht eine 1 davor.", false);
    inDenBetreff(kennung);
  };

  feld("adresseKnopf").onclick = function () {
    var kunde = feld("kunde").value.trim();
    var strasse = feld("strasse").value.trim();
    var ort = feld("ort").value.trim();
    if (!kunde) return melde("Bitte den Kundennamen eintragen.", false);
    if (!VorgangsPruefung.hatStrasseMitHausnummer(strasse)) return melde("Bitte Straße mit Hausnummer eintragen.", false);
    inDenBetreff([kunde, strasse, ort].filter(Boolean).join(", "));
  };

  feld("keinVorgangKnopf").onclick = function () {
    inDenBetreff(VorgangsPruefung.kennwort);
  };

  feld("nummer").onkeydown = function (e) {
    if (e.key === "Enter") feld("nummerKnopf").click();
  };
});
