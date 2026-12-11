const BLATT = 'Wunschliste';
const FARBEN = ['#f22626', '#ffe040', '#40d959', '#598cff', '#ff8c26'];

function kopfZeile(s) {
  const a = s.getRange(1, 1, Math.min(s.getLastRow(), 10), 1).getValues().flat();
  return a.indexOf('Artikel') + 1;
}

// Positionen der drei Tabellen immer frisch lesen
function anker_(s) {
  const kopf = kopfZeile(s);
  const a = s.getRange(1, 1, s.getLastRow(), 1).getValues().flat();
  const gutschein = a.indexOf('Gutscheine & Coupons') + 1;
  const ziel = a.indexOf('Reserviert / Gekauft') + 1;
  if (!kopf || !gutschein || !ziel) return null;
  return { kopf, gutschein, ziel };
}

function letzteOben_(s, kopf, gutschein) {
  let letzte = gutschein - 1;
  while (letzte > kopf && s.getRange(letzte, 1).getValue() === '') letzte--;
  return letzte;
}

function sortiereOben(s) {
  const kopf = kopfZeile(s);
  const a = s.getRange(1, 1, s.getLastRow(), 1).getValues().flat();
  const gutschein = a.indexOf('Gutscheine & Coupons') + 1;
  if (!kopf || !gutschein) return;
  const letzte = letzteOben_(s, kopf, gutschein);
  const anzahl = letzte - kopf;
  if (anzahl > 1) {
    s.getRange(kopf + 1, 1, anzahl, 6).sort([{ column: 3, ascending: false }, { column: 2, ascending: true }]);
  }
}

function schutzAktualisieren(s) {
  s = s || SpreadsheetApp.getActive().getSheetByName(BLATT);
  const schutz = s.getProtections(SpreadsheetApp.ProtectionType.SHEET)[0];
  if (!schutz) return;
  const kopf = kopfZeile(s);
  const a = s.getRange(1, 1, s.getLastRow(), 1).getValues().flat();
  const gutschein = a.indexOf('Gutscheine & Coupons') + 1;
  const ziel = a.indexOf('Reserviert / Gekauft') + 1;
  if (!kopf || !gutschein || !ziel) return;
  const frei = [s.getRange(kopf + 1, 6, gutschein - 1 - kopf, 1)];
  if (s.getLastRow() > ziel) {
    const status = s.getRange(ziel + 1, 6, s.getLastRow() - ziel, 1).getValues().flat();
    status.forEach((w, i) => {
      if (w === 'Reserviert') frei.push(s.getRange(ziel + 1 + i, 6));
    });
  }
  schutz.setUnprotectedRanges(frei);
}

// Leere Zeile am Ende der oberen Tabelle mit Dropdown "Noch Offen"
function neueZeileOben_(s) {
  const p = anker_(s);
  const letzte = letzteOben_(s, p.kopf, p.gutschein);
  let neu;
  if (letzte > p.kopf) {
    s.insertRowBefore(letzte);
    neu = letzte;
  } else {
    s.insertRowAfter(p.kopf);
    neu = p.kopf + 1;
  }
  const regel = SpreadsheetApp.newDataValidation()
    .requireValueInList(['Noch Offen', 'Reserviert'], true)
    .setAllowInvalid(false).build();
  s.getRange(neu, 6).setDataValidation(regel).setValue('Noch Offen');
  return neu;
}

// Zeile aus der oberen Tabelle nach "Reserviert / Gekauft" verschieben
function nachUnten_(s, zeile, status) {
  const p = anker_(s);
  let neu = p.ziel + 1;
  while (s.getRange(neu, 1).getValue() !== '') neu++;
  s.getRange(zeile, 1, 1, 5).copyTo(s.getRange(neu, 1, 1, 5));
  s.getRange(neu, 6).setValue(status);
  s.deleteRow(zeile);
  sortiereOben(s);
}

// Zeile aus "Reserviert / Gekauft" zurück in die obere Tabelle
function nachOben_(s, zeile) {
  const neu = neueZeileOben_(s);
  const quelle = zeile + 1;
  s.getRange(quelle, 1, 1, 5).copyTo(s.getRange(neu, 1, 1, 5));
  s.deleteRow(quelle);
  sortiereOben(s);
}

function beiAenderung(e) {
  if (!e || !e.range) return;
  const r = e.range;
  const s = r.getSheet();
  if (s.getName() !== BLATT) return;
  const zeile = r.getRow();
  const spalte = r.getColumn();
  if (spalte !== 3 && spalte !== 6) return;
  if (r.getNumRows() !== 1 || r.getNumColumns() !== 1) return;
  const wert = String(e.value);

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const p = anker_(s);
    if (!p || zeile <= p.kopf) return;

    if (spalte === 3) {
      if (zeile < p.gutschein) sortiereOben(s);
      return;
    }

    if (!s.getRange(zeile, 1).getValue()) return;

    if (zeile < p.gutschein && wert === 'Reserviert') {
      nachUnten_(s, zeile, 'Reserviert');
    } else if (zeile > p.ziel && wert === 'Noch Offen') {
      nachOben_(s, zeile);
    }
    schutzAktualisieren(s);
  } finally {
    lock.releaseLock();
  }
}

function zeichne(s, zeile, phase) {
  const zelle = s.getRange(zeile, 1);
  const text = String(zelle.getValue());
  if (!text) return;
  const grund = SpreadsheetApp.newTextStyle()
    .setForegroundColor('#8c998c').setFontSize(12).setBold(false).build();
  const b = SpreadsheetApp.newRichTextValue().setText(text)
    .setTextStyle(0, text.length, grund);
  let k = 0;
  for (let i = 0; i < text.length; i++) {
    if (text[i] === '●') {
      const stil = SpreadsheetApp.newTextStyle()
        .setForegroundColor(FARBEN[(k + phase) % FARBEN.length])
        .setFontSize(22).setBold(true).build();
      b.setTextStyle(i, i + 1, stil);
      k++;
    }
  }
  zelle.setRichTextValue(b.build());
}

function funkeln() {
  const stunde = Number(Utilities.formatDate(new Date(), 'Europe/Vienna', 'H'));
  if (stunde < 8) return;
  const s = SpreadsheetApp.getActive().getSheetByName(BLATT);
  for (let i = 0; i < 18; i++) {
    zeichne(s, 1, Math.floor(Date.now() / 2000));
    SpreadsheetApp.flush();
    if (i < 17) Utilities.sleep(2500);
  }
}

function einrichten() {
  // Nur im Editor: anonyme Website-Besucher haben keine E-Mail
  if (!Session.getActiveUser().getEmail()) throw new Error('Nur im Editor ausführen.');
  ScriptApp.getProjectTriggers().forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('beiAenderung')
    .forSpreadsheet(SpreadsheetApp.getActive())
    .onEdit()
    .create();
  ScriptApp.newTrigger('funkeln').timeBased().everyMinutes(1).create();
}

function jetztSortieren() {
  sortiereOben(SpreadsheetApp.getActive().getSheetByName(BLATT));
}
