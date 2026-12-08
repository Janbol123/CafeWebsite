const BLAD_NAAM = "Blad1";
const MAX_PLEKKEN = 30;

/**
 * Opent Index.html (met hoofdletter I) wanneer je de Web-app link opent.
 */
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Café Pluk Amsterdam | Reserveren')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * Richt de spreadsheet in met de juiste kolommen en voorbeeldgegevens.
 * Voer deze functie 1 keer uit via de knop "Uitvoeren".
 */
function SetupDatabase() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let blad = ss.getSheetByName(BLAD_NAAM);

  if (!blad) {
    blad = ss.insertSheet(BLAD_NAAM);
  }

  blad.clear();

  const koppen = [["Naam", "dag", "uur", "datum", "persoon"]];
  blad.getRange(1, 1, 1, 5).setValues(koppen);
  blad.getRange(1, 1, 1, 5).setFontWeight("bold");

  const voorbeeldGegevens = [
    ["Sanne de Vries", "Vrijdag", "19:00", "2026-12-18", 4],
    ["Daan Bakker", "Vrijdag", "19:00", "2026-12-18", 6],
    ["Lisa Jansen", "Zaterdag", "20:00", "2026-12-19", 2]
  ];
  blad.getRange(2, 1, voorbeeldGegevens.length, 5).setValues(voorbeeldGegevens);
  blad.autoResizeColumns(1, 5);
}

/**
 * Wordt direct aangeroepen vanuit Index.html via google.script.run
 */
function slaReserveringOp(data) {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const blad = ss.getSheetByName(BLAD_NAAM);

    const naam = String(data.naam || "").trim();
    const dag = String(data.dag || "").trim();
    const uur = String(data.uur || "").trim();
    const datum = String(data.datum || "").trim();
    const persoon = parseInt(data.persoon, 10) || 0;

    if (!naam || !dag || !uur || !datum || persoon < 1) {
      return {
        succes: false,
        melding: "Vul je naam, datum, uur en aantal personen in."
      };
    }

    const gekozenMoment = new Date(datum + "T" + uur);
    if (gekozenMoment < new Date()) {
      return {
        succes: false,
        melding: "Je kunt geen tafel reserveren op een datum of uur in het verleden."
      };
    }

    const rijen = blad.getDataRange().getValues();
    let bezettePlekken = 0;

    for (let i = 1; i < rijen.length; i++) {
      const rijUur = formateerUur(rijen[i][2]);
      const rijDatum = formateerDatum(rijen[i][3]);
      const rijPersoon = Number(rijen[i][4]) || 0;

      if (rijDatum === datum && rijUur === uur) {
        bezettePlekken += rijPersoon;
      }
    }

    if (bezettePlekken + persoon > MAX_PLEKKEN) {
      const vrijePlekken = Math.max(0, MAX_PLEKKEN - bezettePlekken);
      return {
        succes: false,
        melding: "Helaas, er zijn op " + dag + " (" + datum + ") om " + uur + " uur nog maar " + vrijePlekken + " plekken vrij."
      };
    }

    blad.appendRow([naam, dag, uur, datum, persoon]);

    const nieuweVrijePlekken = MAX_PLEKKEN - (bezettePlekken + persoon);
    return {
      succes: true,
      vrije_plekken: nieuweVrijePlekken,
      melding: "Gelukt " + naam + "! Tafel voor " + persoon + " personen gereserveerd op " + dag + " (" + datum + ") om " + uur + " uur."
    };

  } catch (fout) {
    return {
      succes: false,
      melding: "Er ging iets mis bij het opslaan: " + fout.message
    };
  }
}

function formateerDatum(waarde) {
  if (waarde instanceof Date) {
    return Utilities.formatDate(waarde, Session.getScriptTimeZone(), "yyyy-MM-dd");
  }
  return String(waarde).trim();
}

function formateerUur(waarde) {
  if (waarde instanceof Date) {
    return Utilities.formatDate(waarde, Session.getScriptTimeZone(), "HH:mm");
  }
  return String(waarde).trim();
}
