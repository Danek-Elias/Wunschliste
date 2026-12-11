// Website: doGet + die einzigen Aktionen, die die Seite ausführen darf.
// Hilfsfunktionen enden auf "_", damit sie nicht per google.script.run aufrufbar sind.

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle("Elias' Wunschliste")
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- Öffentlich ---------- */

// Gekaufte Artikel bekommt nur, wer das Passwort mitschickt
function holeListe(passwort) {
  return ansicht_(lies_(blatt_()), istInhaber_(passwort));
}

function reserviere(ref, passwort) {
  const voll = istInhaber_(passwort);
  return mitSperre_(s => {
    const e = finde_(s, ref, 'offen');
    nachUnten_(s, e.zeile, 'Reserviert');
  }, voll);
}

// Reserviert: jeder darf zurückstellen. Gekauft: nur mit Passwort.
function stelleZurueck(ref, passwort) {
  const voll = istInhaber_(passwort);
  return mitSperre_(s => {
    const e = finde_(s, ref, 'reserviert');
    if (e.status === 'Gekauft' && !voll) throw new Error('Die Liste hat sich geändert. Bitte neu laden.');
    nachOben_(s, e.zeile);
  }, voll);
}

/* ---------- Nur mit Passwort ---------- */

function pruefePasswort(passwort) {
  pruefe_(passwort);
  return true;
}

function setzeGekauft(ref, passwort) {
  pruefe_(passwort);
  return mitSperre_(s => {
    const e = finde_(s, ref, 'offen', 'reserviert');
    if (e.bereich === 'offen') nachUnten_(s, e.zeile, 'Gekauft');
    else s.getRange(e.zeile, 6).setValue('Gekauft');
  }, true);
}

function bearbeite(ref, daten, passwort) {
  pruefe_(passwort);
  return mitSperre_(s => {
    const e = finde_(s, ref, 'offen', 'gutscheine', 'reserviert');
    const werte = pruefeDaten_(daten, e.bereich === 'gutscheine');
    s.getRange(e.zeile, 1, 1, 5).setValues([werte]);
    if (e.bereich === 'offen') sortiereOben(s);
  }, true);
}

function loesche(ref, passwort) {
  pruefe_(passwort);
  return mitSperre_(s => {
    const e = finde_(s, ref, 'offen', 'gutscheine', 'reserviert');
    s.deleteRow(e.zeile);
  }, true);
}

function neuerArtikel(daten, passwort) {
  pruefe_(passwort);
  const werte = pruefeDaten_(daten, false);
  return mitSperre_(s => {
    const neu = neueZeileOben_(s);
    s.getRange(neu, 1, 1, 5).setValues([werte]);
    sortiereOben(s);
  }, true);
}

/* ---------- Intern ---------- */

function blatt_() {
  return SpreadsheetApp.getActive().getSheetByName(BLATT);
}

// Führt eine Änderung unter Sperre aus, setzt den Schutz neu und gibt die frische Liste zurück
function mitSperre_(fn, voll) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('Gerade viel los. Bitte gleich nochmal versuchen.');
  try {
    const s = blatt_();
    fn(s);
    schutzAktualisieren(s);
    SpreadsheetApp.flush();
    return ansicht_(lies_(s), voll);
  } finally {
    lock.releaseLock();
  }
}

// Ohne Passwort: gekaufte Artikel weglassen
function ansicht_(liste, voll) {
  if (!voll) liste.reserviert = liste.reserviert.filter(e => e.status !== 'Gekauft');
  return liste;
}

// Wie pruefe_, wirft aber nicht. Falsche Passwörter zählen trotzdem als Fehlversuch.
function istInhaber_(passwort) {
  if (passwort == null || passwort === '') return false;
  try {
    pruefe_(passwort);
    return true;
  } catch (e) {
    return false;
  }
}

function pruefe_(passwort) {
  const cache = CacheService.getScriptCache();
  const fehl = Number(cache.get('fehlversuche') || 0);
  if (fehl >= 10) throw new Error('Zu viele Fehlversuche. Bitte in 15 Minuten nochmal.');
  const soll = PropertiesService.getScriptProperties().getProperty('WEB_PASSWORT');
  if (!soll) throw new Error('Es ist noch kein Passwort eingerichtet.');
  if (typeof passwort !== 'string' || passwort !== soll) {
    cache.put('fehlversuche', String(fehl + 1), 900);
    throw new Error('Falsches Passwort.');
  }
}

// Liest alle Artikel. Eine Zeile zählt nur, wenn Artikel gefüllt und Wichtigkeit eine Zahl ist.
function lies_(s) {
  const p = anker_(s);
  if (!p) throw new Error('Aufbau der Tabelle nicht erkannt.');
  const n = s.getLastRow();
  const w = s.getRange(1, 1, n, 6).getValues();
  const links = s.getRange(1, 5, n, 1).getRichTextValues();
  const liste = { stand: Utilities.formatDate(new Date(), 'Europe/Vienna', 'yyyy-MM-dd'), offen: [], gutscheine: [], reserviert: [] };
  for (let i = p.kopf; i < n; i++) {
    const zeile = i + 1;
    const [artikel, preis, wichtigkeit, info, link, status] = w[i];
    if (zeile === p.gutschein || zeile === p.ziel) continue;
    if (typeof artikel !== 'string' || !artikel.trim() || artikel === 'Artikel' || typeof wichtigkeit !== 'number') continue;
    const e = {
      zeile: zeile,
      artikel: artikel,
      preis: typeof preis === 'number' ? preis : String(preis),
      wichtigkeit: wichtigkeit,
      info: String(info),
      link: sichererLink_((links[i][0] && links[i][0].getLinkUrl()) || link)
    };
    if (zeile < p.gutschein) {
      e.status = 'Noch Offen';
      liste.offen.push(e);
    } else if (zeile < p.ziel) {
      liste.gutscheine.push(e);
    } else if (status === 'Reserviert' || status === 'Gekauft') {
      e.status = status;
      liste.reserviert.push(e);
    }
  }
  return liste;
}

// Sucht den Artikel neu (Zeilen verschieben sich). Erst Zeile + Name, sonst eindeutiger Name.
function finde_(s, ref, ...bereiche) {
  if (!ref || typeof ref !== 'object' || !Number.isInteger(ref.zeile) || typeof ref.artikel !== 'string' || ref.artikel.length > 200) {
    throw new Error('Ungültige Anfrage.');
  }
  const liste = lies_(s);
  const kandidaten = [];
  bereiche.forEach(b => liste[b].forEach(e => {
    if (e.artikel === ref.artikel) kandidaten.push(Object.assign({ bereich: b }, e));
  }));
  const genau = kandidaten.filter(e => e.zeile === ref.zeile);
  if (genau.length === 1) return genau[0];
  if (kandidaten.length === 1) return kandidaten[0];
  throw new Error('Die Liste hat sich geändert. Bitte neu laden.');
}

function pruefeDaten_(d, gutschein) {
  if (!d || typeof d !== 'object') throw new Error('Ungültige Anfrage.');
  const artikel = text_(d.artikel, 100, true, 'Artikel');
  let preis;
  if (gutschein) {
    preis = text_(d.preis, 20, true, 'Preis');
  } else {
    preis = Number(String(d.preis == null ? '' : d.preis).trim().replace(',', '.'));
    if (!isFinite(preis) || preis < 0 || preis > 100000 || String(d.preis).trim() === '') throw new Error('Preis bitte als Zahl, z. B. 19,99.');
    preis = Math.round(preis * 100) / 100;
  }
  const wichtigkeit = Number(String(d.wichtigkeit == null ? '' : d.wichtigkeit).trim().replace(',', '.'));
  if (!(wichtigkeit >= 1 && wichtigkeit <= 10) || wichtigkeit * 2 !== Math.round(wichtigkeit * 2)) {
    throw new Error('Wichtigkeit bitte von 1 bis 10 (auch ,5).');
  }
  const info = text_(d.info, 300, false, 'Zusatz Infos');
  const link = String(d.link == null ? '' : d.link).trim();
  if (link && (link.length > 500 || !sichererLink_(link))) throw new Error('Link muss mit https:// beginnen.');
  return [artikel, preis, wichtigkeit, info, link];
}

// Text prüfen; führendes = + - @ wird als Text gespeichert, nie als Formel
function text_(v, max, pflicht, name) {
  let t = String(v == null ? '' : v).trim();
  if (pflicht && !t) throw new Error(name + ' fehlt.');
  if (t.length > max) throw new Error(name + ' ist zu lang (max. ' + max + ' Zeichen).');
  if (/^[=+\-@]/.test(t)) t = "'" + t;
  return t;
}

function sichererLink_(u) {
  u = String(u || '').trim();
  return /^https?:\/\/[^\s"'<>]+$/i.test(u) ? u : '';
}
