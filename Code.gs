// Hvem Hvad Hvor – gemmer alt i dette Google Sheet.
// 1) Skift koden herunder til en kode, kun du kender.
const KODE = 'SKIFT-MIG';

const T = {
  Elever: ['id', 'navn', 'aktiv', 'ikke_til_stede (fx man-pm; ons-am)'],
  Opgaver: ['id', 'navn', 'aktiv', 'farve'],
  Kategorier: ['id', 'navn', 'aktiv'],
  Fordeling: ['dato', 'periode', 'elev_id', 'maal_id', 'elev', 'maal'],
  Elevvisning: ['json (det eleverne ser)']
};

function nyId() { return Utilities.getUuid().slice(0, 8); }

function sheet(n) {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let s = book.getSheetByName(n);
  if (s) return s;
  s = book.insertSheet(n);
  s.getRange(1, 1, 1, T[n].length).setValues([T[n]]).setFontWeight('bold');
  s.setFrozenRows(1);
  if (n === 'Fordeling') s.getRange('A:A').setNumberFormat('@');
  if (n === 'Opgaver') {
    const d = [['Belægning', 150], ['Buskrydning', 200], ['Stok', 30], ['Blade', 270], ['Stauder', 350]];
    s.getRange(2, 1, d.length, 4).setValues(d.map(x => [nyId(), x[0], 'Ja', x[1]]));
  }
  if (n === 'Kategorier') {
    const d = ['Syg', 'Praktik', 'Fraværende', 'Udeblivet', 'Eksamen'];
    s.getRange(2, 1, d.length, 3).setValues(d.map(x => [nyId(), x, 'Ja']));
  }
  ['Ark1', 'Sheet1'].forEach(x => {
    const g = book.getSheetByName(x);
    if (g && book.getSheets().length > 1 && g.getLastRow() === 0) book.deleteSheet(g);
  });
  return s;
}

function tabel(n) {
  const v = sheet(n).getDataRange().getDisplayValues();
  v.shift();
  return v.filter(r => r.some(c => c !== ''));
}

function sikrIds(n) {
  const s = sheet(n), last = s.getLastRow();
  if (last < 2) return;
  const r = s.getRange(2, 1, last - 1, 2).getValues();
  let ch = false;
  r.forEach(x => { if (x[1] !== '' && x[0] === '') { x[0] = nyId(); ch = true; } });
  if (ch) s.getRange(2, 1, last - 1, 1).setValues(r.map(x => [x[0]]));
}

function lasAlt() {
  ['Elever', 'Opgaver', 'Kategorier'].forEach(sikrIds);
  const til = v => String(v).trim().toLowerCase() !== 'nej';
  const ud = {
    elever: tabel('Elever').map(r => ({ id: r[0], navn: r[1], on: til(r[2]), fri: String(r[3] || '').toLowerCase().split(/[;, ]+/).filter(Boolean) })).filter(x => x.navn),
    opgaver: tabel('Opgaver').map(r => ({ id: r[0], navn: r[1], on: til(r[2]), h: Number(r[3]) || 200 })).filter(x => x.navn),
    kategorier: tabel('Kategorier').map(r => ({ id: r[0], navn: r[1], on: til(r[2]) })).filter(x => x.navn),
    dage: {}
  };
  tabel('Fordeling').forEach(r => {
    const o = ud.dage[r[0]] || (ud.dage[r[0]] = { am: {}, pm: {}, st: {} });
    if (r[1] === 'am') o.am[r[2]] = r[3];
    else if (r[1] === 'pm') o.pm[r[2]] = r[3];
    else o.st[r[2]] = r[3];
  });
  return ud;
}

function skrivListe(n, rows) {
  const s = sheet(n), w = T[n].length, last = s.getLastRow();
  s.getRange(1, 1, 1, w).setValues([T[n]]);
  if (last > 1) s.getRange(2, 1, last - 1, w).clearContent();
  if (rows.length) s.getRange(2, 1, rows.length, w).setValues(rows);
}

function skrivDag(d, rows) {
  const s = sheet('Fordeling'), last = s.getLastRow();
  const navne = {};
  ['Elever', 'Opgaver', 'Kategorier'].forEach(n => tabel(n).forEach(r => { navne[r[0]] = r[1]; }));
  let behold = [];
  if (last > 1) behold = s.getRange(2, 1, last - 1, 6).getDisplayValues().filter(r => r[0] !== '' && r[0] !== d);
  const nye = rows.map(r => [d, r[0], r[1], r[2], navne[r[1]] || '', navne[r[2]] || '']);
  const alle = behold.concat(nye);
  if (last > 1) s.getRange(2, 1, last - 1, 6).clearContent();
  if (alle.length) s.getRange(2, 1, alle.length, 6).setValues(alle);
}

function svar(o) {
  return ContentService.createTextOutput(typeof o === 'string' ? o : JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const p = e.parameter || {};
  if (p.a === 'elev') return svar(sheet('Elevvisning').getRange('A2').getValue() || '{"d":"","t":[]}');
  if (p.a === 'alt' && p.k === KODE) return svar(lasAlt());
  return svar({ fejl: 'kode' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(15000);
    const b = JSON.parse(e.postData.contents);
    if (b.k !== KODE) return svar({ fejl: 'kode' });
    if (b.a === 'lister') {
      skrivListe('Elever', b.elever.map(x => [x.id, x.navn, x.on ? 'Ja' : 'Nej', (x.fri || []).join('; ')]));
      skrivListe('Opgaver', b.opgaver.map(x => [x.id, x.navn, x.on ? 'Ja' : 'Nej', x.h]));
      skrivListe('Kategorier', b.kategorier.map(x => [x.id, x.navn, x.on ? 'Ja' : 'Nej']));
    } else if (b.a === 'dag') {
      skrivDag(b.d, b.rows);
    } else if (b.a === 'publish') {
      sheet('Elevvisning').getRange('A2').setValue(JSON.stringify(b.snap));
    }
    return svar({ ok: true });
  } catch (err) {
    return svar({ fejl: String(err) });
  } finally {
    lock.releaseLock();
  }
}
