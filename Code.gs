/**
 * Magazyn QR — backend w Google Sheets (Apps Script).
 * Arkusz "Produkty": Kod | Nazwa | Min | Max
 * Arkusz "Wpisy":    Data | Produkt | Kod | Ilość | PP | Kto | ID | Typ | Dokument | Data faktury
 * Arkusz "Zestawy":  Zestaw | Kod | Ilość   (jeden wiersz = jeden produkt w zestawie)
 *
 * Typ: Wydanie (puste = Wydanie, starsze wpisy), Przyjęcie, Korekta (inwentaryzacja).
 * Stan = przyjęcia − wydania + korekty (Ilość korekty ma znak, np. -3).
 *
 * PIN (wpisywany raz w aplikacji na telefonie) NIE jest w tym pliku — trzymamy go
 * we właściwościach skryptu: Ustawienia projektu (⚙) → Właściwości skryptu →
 * Właściwość: PIN, Wartość: twój PIN. Dzięki temu przy aktualizacji wklejasz cały plik bez zmian.
 * Zmiana PIN-u tam = wszyscy muszą wpisać nowy.
 *
 * Ochrona przed zgadywaniem PIN-u: każda błędna próba czeka ~2 s, a po
 * MAX_FAILS błędnych próbach w ciągu 10 minut skrypt blokuje się na LOCK_MIN minut
 * (dla wszystkich) i zapisuje zdarzenie w arkuszu "Bezpieczeństwo".
 */
const MAX_FAILS = 30, LOCK_MIN = 5;
function pin() {
  return PropertiesService.getScriptProperties().getProperty('PIN') || '';
}

// zwraca odpowiedź z błędem albo null, gdy PIN się zgadza
function checkPin(given) {
  const p = pin();
  if (!p) return json({ ok: false, error: 'Brak PIN-u w ustawieniach skryptu — kierownik musi go ustawić (Właściwości skryptu → PIN)' });
  const cache = CacheService.getScriptCache();
  if (cache.get('lockout')) return json({ ok: false, locked: true, error: 'Zbyt wiele błędnych prób PIN-u. Spróbuj ponownie za kilka minut.' });
  if (typeof given === 'string' && given === p) return null;
  Utilities.sleep(2000);
  const fails = (Number(cache.get('fails')) || 0) + 1;
  cache.put('fails', String(fails), 600);
  if (fails >= MAX_FAILS) {
    cache.put('lockout', '1', LOCK_MIN * 60);
    cache.remove('fails');
    logSecurity('Blokada na ' + LOCK_MIN + ' min: ' + fails + ' błędnych prób PIN-u w ciągu 10 minut');
  }
  return json({ ok: false, error: 'Złe hasło (TOKEN)' });
}

function logSecurity(msg) {
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName('Bezpieczeństwo') || ss.insertSheet('Bezpieczeństwo');
    if (sh.getLastRow() === 0) sh.appendRow(['Data', 'Zdarzenie']);
    sh.appendRow([new Date(), msg]);
  } catch (err) {}
}

function readItems() {
  return json({ ok: true, items: rows('Produkty').filter(r => r[0]).map(r => ({ code: String(r[0]), name: String(r[1]), min: Number(r[2]) || 0, max: Number(r[3]) || 0 })), sets: readSets() });
}

// Zestawy (szablony wydań): [{ name, items: [{ code, qty }] }] w kolejności z arkusza
function setsSheet() {
  const ss = SpreadsheetApp.getActive();
  let s = ss.getSheetByName('Zestawy');
  if (!s) { s = ss.insertSheet('Zestawy'); s.appendRow(['Zestaw', 'Kod', 'Ilość']); s.setFrozenRows(1); }
  return s;
}
function readSets() {
  const s = SpreadsheetApp.getActive().getSheetByName('Zestawy');
  if (!s || s.getLastRow() < 2) return [];
  const out = [], by = {};
  s.getRange(2, 1, s.getLastRow() - 1, 3).getValues().forEach(r => {
    const n = String(r[0]).trim(), c = String(r[1]).trim();
    if (!n || !c) return;
    if (!by[n]) { by[n] = { name: n, items: [] }; out.push(by[n]); }
    by[n].items.push({ code: c, qty: Number(r[2]) || 1 });
  });
  return out;
}
function removeSetRows(s, name) {
  const key = name.toLowerCase();
  if (s.getLastRow() < 2) return;
  const names = s.getRange(2, 1, s.getLastRow() - 1, 1).getValues();
  for (let i = names.length - 1; i >= 0; i--) if (String(names[i][0]).trim().toLowerCase() === key) s.deleteRow(i + 2);
}

function readEntries(limitParam) {
  const limit = Number(limitParam) || 5000;
  const tz = Session.getScriptTimeZone();
  const sheet = rows('Wpisy');
  const all = sheet
    .map((r, i) => ({ r, row: i + 2 }))
    .filter(x => x.r[2]);
  const out = all.slice(-limit).reverse().map(({ r, row }) => ({
    at: r[0] instanceof Date ? Utilities.formatDate(r[0], tz, 'yyyy-MM-dd HH:mm') : String(r[0]),
    name: String(r[1]), code: String(r[2]), qty: Number(r[3]), pp: String(r[4]), by: String(r[5]),
    id: r[6] ? String(r[6]) : 'row-' + row, type: typeOf(r), doc: String(r[8] || ''),
    invDate: r[9] instanceof Date ? Utilities.formatDate(r[9], tz, 'yyyy-MM-dd') : String(r[9] || '')
  }));
  return json({ ok: true, entries: out, stock: stockMap(sheet) });
}

function setup() {
  const ss = SpreadsheetApp.getActive();
  let p = ss.getSheetByName('Produkty');
  if (!p) {
    p = ss.insertSheet('Produkty');
    p.appendRow(['Kod', 'Nazwa', 'Min', 'Max']);
    p.appendRow(['MAG-ZEGAR', 'Zegar']);
    p.setFrozenRows(1);
  }
  let w = ss.getSheetByName('Wpisy');
  if (!w) {
    w = ss.insertSheet('Wpisy');
    w.appendRow(['Data', 'Produkt', 'Kod', 'Ilość', 'PP', 'Kto', 'ID', 'Typ', 'Dokument', 'Data faktury']);
    w.setFrozenRows(1);
    w.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
    w.getRange('E:E').setNumberFormat('@');
  }
  ensureColumns();
}

// starsze wersje arkusza bez kolumn ID / Typ / Dokument / Min — dopisz nagłówki
function ensureColumns() {
  const ss = SpreadsheetApp.getActive();
  const w = ss.getSheetByName('Wpisy'), p = ss.getSheetByName('Produkty');
  const head = w.getRange(1, 1, 1, 10).getValues()[0];
  if (!head[6]) w.getRange(1, 7).setValue('ID');
  if (!head[7]) w.getRange(1, 8).setValue('Typ');
  if (!head[8]) { w.getRange(1, 9).setValue('Dokument'); w.getRange('I:I').setNumberFormat('@'); }
  if (!head[9]) { w.getRange(1, 10).setValue('Data faktury'); w.getRange('J:J').setNumberFormat('@'); }
  if (!p.getRange(1, 3).getValue()) p.getRange(1, 3).setValue('Min');
  if (!p.getRange(1, 4).getValue()) p.getRange(1, 4).setValue('Max');
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function rows(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, Math.max(sh.getLastColumn(), 10)).getValues();
}

const TYPES = { 'Przyjęcie': 'P', 'Korekta': 'K' };  // reszta (też puste) = Wydanie 'W'
function typeOf(r) { return TYPES[String(r[7])] || 'W'; }
function signed(r) { const q = Number(r[3]) || 0, t = typeOf(r); return t === 'P' || t === 'K' ? q : -q; }

function stockMap(all) {
  const m = {};
  all.forEach(r => { if (r[2]) m[String(r[2])] = (m[String(r[2])] || 0) + signed(r); });
  return m;
}

function addRows(data) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Wpisy');
  data = data.map(r => r.length < 10 ? r.concat(new Array(10 - r.length).fill('')) : r);
  sh.getRange(sh.getLastRow() + 1, 1, data.length, 10).setValues(data);
}

// data wystawienia faktury: tylko poprawna data RRRR-MM-DD, inaczej puste
function invDateOf(body) {
  const d = String(body.invDate || '').trim();
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return '';
  const t = new Date(d + 'T12:00:00Z');
  return isNaN(t) || t.toISOString().slice(0, 10) !== d ? '' : d;
}

function invKey(d) { return String(d || '').trim().replace(/\s+/g, ' ').toUpperCase(); }

function newId() {
  return Utilities.getUuid().slice(0, 12);
}

// Zapytania GET (z PIN-em w adresie) nie są obsługiwane — wszystko idzie POST-em.
// Parametry adresu są celowo ignorowane, żeby PIN nigdy nie był przetwarzany z URL-a.

// ===== Routery LTE (router + karta SIM jako jedna rzecz, rozpoznawana po numerze telefonu) =====
// Arkusz "LTE":      Kod | Numer | Operator | Typ | Gdzie | Miejsce | Od | Sprawdzone | Uwagi | Kto
// Arkusz "LTE ruch": Data | Kod | Numer | Akcja | Gdzie | Miejsce | Kto | Uwagi
// Gdzie: PP (Miejsce = numer PP i miejscowość) / Biuro / Inne (Miejsce = opis, np. „zastępczy Łódź”).
const LTE_WHERE = { pp: 'PP', biuro: 'Biuro', inne: 'Inne' };
function lteSheets() {
  const ss = SpreadsheetApp.getActive();
  let l = ss.getSheetByName('LTE'), h = ss.getSheetByName('LTE ruch');
  if (!l) {
    l = ss.insertSheet('LTE');
    l.appendRow(['Kod', 'Numer', 'Operator', 'Typ', 'Gdzie', 'Miejsce', 'Od', 'Sprawdzone', 'Uwagi', 'Kto']);
    l.setFrozenRows(1); l.getRange('A:F').setNumberFormat('@'); l.getRange('I:J').setNumberFormat('@');
    l.getRange('G:H').setNumberFormat('yyyy-mm-dd hh:mm');
  }
  if (!h) {
    h = ss.insertSheet('LTE ruch');
    h.appendRow(['Data', 'Kod', 'Numer', 'Akcja', 'Gdzie', 'Miejsce', 'Kto', 'Uwagi']);
    h.setFrozenRows(1); h.getRange('B:H').setNumberFormat('@'); h.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
  }
  return { l, h };
}
// tekst od użytkownika: bez wiodących znaków formuły (=, +, -, @), żeby arkusz nie potraktował go jak formuły
function cleanText(v, max) {
  let t = String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, max || 200);
  if (/^[=+\-@]/.test(t)) t = "'" + t;
  return t;
}
const unq = v => String(v == null ? '' : v).replace(/^'/, '');
function lteDate(d, tz) { return d instanceof Date ? Utilities.formatDate(d, tz, 'yyyy-MM-dd HH:mm') : unq(d); }
function readLte() {
  const tz = Session.getScriptTimeZone(); lteSheets();
  const routers = rows('LTE').filter(r => r[0]).map(r => ({ code: unq(r[0]), number: unq(r[1]), operator: unq(r[2]), type: unq(r[3]) || 'LTE',
    where: unq(r[4]) || 'Biuro', place: unq(r[5]), since: lteDate(r[6], tz), checked: lteDate(r[7], tz), notes: unq(r[8]), by: unq(r[9]) }));
  const hist = rows('LTE ruch').filter(r => r[1]).slice(-3000).reverse().map(r => ({ at: lteDate(r[0], tz), code: unq(r[1]), number: unq(r[2]),
    action: unq(r[3]), where: unq(r[4]), place: unq(r[5]), by: unq(r[6]), notes: unq(r[7]) }));
  return json({ ok: true, routers, history: hist });
}
function lteAction(body) {
  const { l, h } = lteSheets(), all = rows('LTE'), now = new Date(), by = cleanText(body.by, 60);
  const find = code => { for (let i = 0; i < all.length; i++) if (unq(all[i][0]) === String(code || '')) return i + 2; return -1; };
  const where = LTE_WHERE[String(body.where || '').toLowerCase()];
  const place = w => w === 'Biuro' ? '' : cleanText(body.place, 120);
  const log = (code, number, action, w, pl, notes) => h.appendRow([now, code, number, action, w || '', pl || '', by, cleanText(notes, 300)]);
  if (body.action === 'lteAdd') {
    const digits = String(body.number || '').replace(/\D/g, '');
    if (digits.length < 9) return json({ ok: false, error: 'Wpisz pełny numer telefonu karty SIM' });
    const code = 'LTE-' + digits;
    if (find(code) > 0) return json({ ok: false, error: 'Router z numerem ' + body.number + ' już jest' });
    const w = where || 'Biuro', pl = place(w);
    if (w !== 'Biuro' && !pl) return json({ ok: false, error: w === 'PP' ? 'Wpisz numer PP' : 'Wpisz, gdzie jest router' });
    const number = cleanText(body.number, 40), typ = String(body.type) === '5G' ? '5G' : 'LTE';
    // „checked”: data ostatniego sprawdzenia RRRR-MM-DD (np. przy przenoszeniu z dawnego arkusza), inaczej teraz
    const ck = /^\d{4}-\d{2}-\d{2}$/.test(String(body.checked || '')) ? new Date(body.checked + 'T12:00:00') : now;
    l.appendRow([code, number, cleanText(body.operator, 40), typ, w, pl, now, isNaN(ck) ? now : ck, cleanText(body.notes, 300), by]);
    log(code, number, 'Dodano', w, pl, body.checked ? 'sprawdzony ' + body.checked : '');
    return json({ ok: true, code });
  }
  const row = find(body.code);
  if (row < 0) return json({ ok: false, error: 'Nie znaleziono routera — odśwież listę' });
  const cur = all[row - 2], code = unq(cur[0]), number = unq(cur[1]);
  if (body.action === 'lteMove') {
    if (!where) return json({ ok: false, error: 'Wybierz, gdzie jest router' });
    const pl = place(where);
    if (where !== 'Biuro' && !pl) return json({ ok: false, error: where === 'PP' ? 'Wpisz numer PP' : 'Wpisz, gdzie jest router' });
    l.getRange(row, 5, 1, 4).setValues([[where, pl, now, now]]); l.getRange(row, 10).setValue(by);
    log(code, number, where === 'PP' ? 'Wydano na PP' : where === 'Biuro' ? 'Zwrot do biura' : 'Przekazano', where, pl, body.notes);
    return json({ ok: true });
  }
  if (body.action === 'lteCheck') {
    l.getRange(row, 8).setValue(now);
    log(code, number, 'Sprawdzono — jest na miejscu', unq(cur[4]), unq(cur[5]), body.notes);
    return json({ ok: true });
  }
  if (body.action === 'lteEdit') {
    const nr = cleanText(body.number, 40);
    if (String(nr).replace(/\D/g, '').length < 9) return json({ ok: false, error: 'Wpisz pełny numer telefonu karty SIM' });
    l.getRange(row, 2, 1, 3).setValues([[nr, cleanText(body.operator, 40), String(body.type) === '5G' ? '5G' : 'LTE']]);
    l.getRange(row, 9).setValue(cleanText(body.notes, 300));
    log(code, nr, 'Zmieniono dane', unq(cur[4]), unq(cur[5]), '');
    return json({ ok: true });
  }
  if (body.action === 'lteDelete') {
    l.deleteRow(row);
    log(code, number, 'Usunięto z listy', unq(cur[4]), unq(cur[5]), '');
    return json({ ok: true });
  }
  return json({ ok: false, error: 'Nieznana operacja' });
}

function doGet() {
  return json({ ok: false, error: 'Nieobsługiwane zapytanie — odśwież aplikację' });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: 'Zły format danych' }); }
  const bad = checkPin(body.token);
  if (bad) return bad;
  if (body.action === 'items') return readItems();
  if (body.action === 'entries') return readEntries(body.limit);
  if (body.action === 'lteList') return readLte();
  const ss = SpreadsheetApp.getActive();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    ensureColumns();
    if (/^lte(Add|Move|Check|Edit|Delete)$/.test(String(body.action))) return lteAction(body);
    if (body.action === 'addItem') {
      const code = String(body.code || '').trim(), name = String(body.name || '').trim();
      if (!code || !name) return json({ ok: false, error: 'Brak kodu lub nazwy' });
      const all = rows('Produkty');
      if (all.some(r => String(r[0]) === code)) return json({ ok: true });
      if (all.some(r => String(r[1]).trim().toLowerCase() === name.toLowerCase()))
        return json({ ok: false, error: 'Produkt „' + name + '” już jest na liście' });
      ss.getSheetByName('Produkty').appendRow([code, name]);
      return json({ ok: true });
    }
    if (body.action === 'saveSet') {
      const name = String(body.name || '').trim(), old = String(body.oldName || '').trim();
      if (!name) return json({ ok: false, error: 'Wpisz nazwę zestawu' });
      const known = {};
      rows('Produkty').forEach(r => { if (r[0]) known[String(r[0])] = true; });
      const seen = {}, lines = [];
      (body.items || []).forEach(l => {
        const c = String(l.code || ''), q = Math.round(Number(l.qty));
        if (known[c] && q > 0 && !seen[c]) { seen[c] = true; lines.push([name, c, q]); }
      });
      if (!lines.length) return json({ ok: false, error: 'Dodaj do zestawu co najmniej jeden produkt' });
      const s = setsSheet();
      if (name.toLowerCase() !== old.toLowerCase() && readSets().some(x => x.name.toLowerCase() === name.toLowerCase()))
        return json({ ok: false, error: 'Zestaw „' + name + '” już istnieje' });
      if (old) removeSetRows(s, old);
      removeSetRows(s, name);
      s.getRange(s.getLastRow() + 1, 1, lines.length, 3).setValues(lines);
      return json({ ok: true });
    }
    if (body.action === 'deleteSet') {
      const name = String(body.name || '').trim();
      if (!name) return json({ ok: false, error: 'Brak nazwy zestawu' });
      removeSetRows(setsSheet(), name);
      return json({ ok: true });
    }
    // wydanie całego zestawu na jeden numer PP — jeden wpis „Wydanie” na każdy produkt
    if (body.action === 'issueSet') {
      const pp = String(body.pp || '').trim();
      if (!pp) return json({ ok: false, error: 'Wpisz numer PP' });
      const names = {};
      rows('Produkty').forEach(r => { if (r[0]) names[String(r[0])] = String(r[1]); });
      const doc = body.set ? 'Zestaw: ' + String(body.set).trim() : '';
      const now = new Date(), seen = {};
      const data = (body.lines || []).filter(l => {
        const c = String(l.code || ''); if (!names[c] || !(Number(l.qty) > 0) || seen[c]) return false; seen[c] = true; return true;
      }).map(l => [now, names[String(l.code)], String(l.code), Math.round(Number(l.qty)), pp, String(body.by || ''), newId(), 'Wydanie', doc]);
      if (!data.length) return json({ ok: false, error: 'Brak produktów do wydania' });
      addRows(data);
      return json({ ok: true, saved: data.length });
    }
    // faktura z kilkoma produktami naraz — jeden wpis „Przyjęcie” na produkt, Dokument = numer faktury
    if (body.action === 'addInvoice') {
      const doc = String(body.doc || '').trim().replace(/\s+/g, ' ');
      if (!doc) return json({ ok: false, error: 'Wpisz numer faktury' });
      const names = {};
      rows('Produkty').forEach(r => { if (r[0]) names[String(r[0])] = String(r[1]); });
      const now = new Date(), seen = {};
      const data = (body.lines || []).filter(l => {
        const c = String(l.code || ''); if (!names[c] || !(Number(l.qty) > 0) || seen[c]) return false; seen[c] = true; return true;
      }).map(l => [now, names[String(l.code)], String(l.code), Math.round(Number(l.qty)), '', String(body.by || ''), newId(), 'Przyjęcie', doc, invDateOf(body)]);
      if (!data.length) return json({ ok: false, error: 'Dodaj do faktury co najmniej jeden produkt' });
      addRows(data);
      return json({ ok: true, saved: data.length });
    }
    // --- edycja i usuwanie faktury (faktura = przyjęcia z tym samym numerem dokumentu) ---
    // Wiersze zmieniamy w miejscu i nowe pozycje wstawiamy obok starych, żeby faktura zachowała
    // swoją datę przyjęcia i miejsce w kolejce (rozliczanie FIFO liczy się z kolejności wierszy).
    if (body.action === 'editInvoice' || body.action === 'deleteInvoice') {
      const sh = ss.getSheetByName('Wpisy'), all = rows('Wpisy');
      const key = invKey(body.oldDoc || body.doc), idx = [];
      all.forEach((r, i) => { if (String(r[7]) === 'Przyjęcie' && invKey(r[8]) === key) idx.push(i + 2); });
      if (!key || !idx.length) return json({ ok: false, error: 'Nie znaleziono faktury — odśwież listę' });
      if (body.action === 'deleteInvoice') {
        for (let i = idx.length - 1; i >= 0; i--) sh.deleteRow(idx[i]);
        return json({ ok: true, deleted: idx.length });
      }
      const doc = String(body.doc || '').trim().replace(/\s+/g, ' ');
      if (!doc) return json({ ok: false, error: 'Wpisz numer faktury' });
      if (invKey(doc) !== key && all.some(r => String(r[7]) === 'Przyjęcie' && invKey(r[8]) === invKey(doc)))
        return json({ ok: false, error: 'Faktura „' + doc + '” już jest — wybierz inny numer' });
      const names = {};
      rows('Produkty').forEach(r => { if (r[0]) names[String(r[0])] = String(r[1]); });
      const want = {}, order = [];
      for (const l of (body.lines || [])) {
        const c = String(l.code || ''), q = Number(l.qty);
        if (!names[c]) return json({ ok: false, error: 'Nieznany produkt — odśwież listę' });
        if (!(q > 0) || q !== Math.round(q)) return json({ ok: false, error: 'Ilość musi być liczbą całkowitą większą od zera' });
        if (want[c] === undefined) order.push(c);
        want[c] = (want[c] || 0) + q;
      }
      if (!order.length) return json({ ok: false, error: 'Faktura musi mieć co najmniej jeden produkt' });
      const date = invDateOf(body), first = all[idx[0] - 2], seen = {}, del = [];
      idx.forEach(rn => {
        const c = String(all[rn - 2][2]);
        if (want[c] !== undefined && !seen[c]) {
          seen[c] = true;
          sh.getRange(rn, 2, 1, 3).setValues([[names[c], c, want[c]]]);
          sh.getRange(rn, 9, 1, 2).setValues([[doc, date]]);
        } else del.push(rn);
      });
      for (let i = del.length - 1; i >= 0; i--) sh.deleteRow(del[i]);
      const add = order.filter(c => !seen[c]).map(c => [first[0], names[c], c, want[c], '', String(body.by || first[5] || ''), newId(), 'Przyjęcie', doc, date]);
      if (add.length) {
        // pierwszy wiersz faktury nigdy nie jest nad usuniętymi, więc jego numer się nie zmienił
        if (seen[String(first[2])]) sh.insertRowsAfter(idx[0], add.length); else sh.insertRowsBefore(idx[0], add.length);
        sh.getRange(seen[String(first[2])] ? idx[0] + 1 : idx[0], 1, add.length, 10).setValues(add);
      }
      return json({ ok: true });
    }
    if (body.action === 'renameItem') {
      const code = String(body.code || ''), name = String(body.name || '').trim();
      if (!name) return json({ ok: false, error: 'Wpisz nową nazwę' });
      const all = rows('Produkty');
      let row = -1;
      for (let i = 0; i < all.length; i++) if (String(all[i][0]) === code) { row = i + 2; break; }
      if (row < 0) return json({ ok: false, error: 'Nie znaleziono produktu — odśwież listę' });
      if (all.some(r => String(r[0]) !== code && String(r[1]).trim().toLowerCase() === name.toLowerCase()))
        return json({ ok: false, error: 'Produkt „' + name + '” już jest na liście' });
      ss.getSheetByName('Produkty').getRange(row, 2).setValue(name);
      // historia pokazuje aktualną nazwę — podmieniamy ją we wpisach tego produktu (kod się nie zmienia)
      const w = ss.getSheetByName('Wpisy');
      if (w.getLastRow() >= 2) {
        const n = w.getLastRow() - 1, codes = w.getRange(2, 3, n, 1).getValues(), names = w.getRange(2, 2, n, 1).getValues();
        let changed = 0;
        for (let i = 0; i < n; i++) if (String(codes[i][0]) === code && names[i][0] !== name) { names[i][0] = name; changed++; }
        if (changed) w.getRange(2, 2, n, 1).setValues(names);
      }
      return json({ ok: true });
    }
    if (body.action === 'deleteItem') {
      const code = String(body.code || '');
      const all = rows('Produkty');
      for (let i = 0; i < all.length; i++) {
        if (String(all[i][0]) === code) { ss.getSheetByName('Produkty').deleteRow(i + 2); return json({ ok: true }); }
      }
      return json({ ok: false, error: 'Nie znaleziono produktu — odśwież listę' });
    }
    if (body.action === 'addEntries') {
      const lines = (body.lines || []).filter(l => Number(l.qty) > 0 && String(l.pp || '').trim());
      if (!lines.length) return json({ ok: false, error: 'Brak poprawnych wierszy' });
      const now = new Date();
      const data = lines.map(l => [now, String(body.name), String(body.code), Number(l.qty), String(l.pp).trim(), String(body.by || ''), newId(), 'Wydanie', '']);
      addRows(data);
      return json({ ok: true, saved: data.length });
    }
    if (body.action === 'addReceipt') {
      const qty = Number(body.qty);
      if (!(qty > 0)) return json({ ok: false, error: 'Wpisz ilość' });
      const rdoc = String(body.doc || '').trim();
      addRows([[new Date(), String(body.name), String(body.code), qty, '', String(body.by || ''), newId(), 'Przyjęcie', rdoc, rdoc ? invDateOf(body) : '']]);
      return json({ ok: true });
    }
    if (body.action === 'inventory') {
      const counted = Number(body.counted), code = String(body.code || '');
      if (!(counted >= 0) || String(body.counted) === '') return json({ ok: false, error: 'Wpisz policzoną ilość' });
      const before = stockMap(rows('Wpisy'))[code] || 0, diff = counted - before;
      addRows([[new Date(), String(body.name), code, diff, '', String(body.by || ''), newId(), 'Korekta', 'Spis: ' + counted]]);
      return json({ ok: true, before: before, diff: diff });
    }
    if (body.action === 'setMin') {
      // min i (opcjonalnie) max — „max” to stan, do którego uzupełniamy przy zamówieniu
      const code = String(body.code || ''), min = Math.max(0, Math.round(Number(body.min) || 0));
      const hasMax = body.max !== undefined, max = Math.max(0, Math.round(Number(body.max) || 0));
      if (hasMax && max && max < min) return json({ ok: false, error: 'Max nie może być mniejszy niż min' });
      const all = rows('Produkty');
      for (let i = 0; i < all.length; i++) {
        if (String(all[i][0]) === code) {
          const sh = ss.getSheetByName('Produkty');
          if (hasMax) sh.getRange(i + 2, 3, 1, 2).setValues([[min, max]]); else sh.getRange(i + 2, 3).setValue(min);
          return json({ ok: true });
        }
      }
      return json({ ok: false, error: 'Nie znaleziono produktu — odśwież listę' });
    }
    if (body.action === 'deleteEntry') {
      const id = String(body.id || '');
      const sh = ss.getSheetByName('Wpisy');
      let row = -1;
      if (id.indexOf('row-') === 0) {
        row = Number(id.slice(4));
      } else {
        const all = rows('Wpisy');
        for (let i = 0; i < all.length; i++) if (String(all[i][6]) === id) { row = i + 2; break; }
      }
      if (row < 2 || row > sh.getLastRow()) return json({ ok: false, error: 'Nie znaleziono wpisu — odśwież listę' });
      sh.deleteRow(row);
      return json({ ok: true });
    }
    return json({ ok: false, error: 'Nieznana akcja' });
  } finally {
    lock.releaseLock();
  }
}
