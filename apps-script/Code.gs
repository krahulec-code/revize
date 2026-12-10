/**
 * Úložiště dat pro aplikaci Revize (https://krahulec-code.github.io/revize/).
 * Vložit do tabulky „Revize data“ na účtu pronajembyty@gmail.com přes Rozšíření → Apps Script.
 * Každou hodinu zapisuje termíny revizí do Google kalendáře tohoto účtu (upozornění přijde do mobilu).
 * @OnlyCurrentDoc
 */
const KLIC = 'SEM_VLOZ_PIN';
const KOLEKCE = ['objekty', 'revize', 'technici'];

function doGet(e) {
  return odpoved(e.parameter.klic, null);
}

function doPost(e) {
  let telo = {};
  try { telo = JSON.parse(e.postData.contents); } catch (err) { return vystup({chyba: 'špatná data'}); }
  return odpoved(telo.klic, telo.data);
}

function odpoved(klic, data) {
  const props = PropertiesService.getScriptProperties();
  const ch = JSON.parse(props.getProperty('chyby') || '{"n":0,"t":0}');
  if (ch.n >= 10 && Date.now() - ch.t < 3600000) return vystup({chyba: 'zamceno'});
  if (klic !== KLIC) {
    props.setProperty('chyby', JSON.stringify({n: (Date.now() - ch.t < 3600000 ? ch.n : 0) + 1, t: Date.now()}));
    return vystup({chyba: 'klic'});
  }
  if (ch.n) props.deleteProperty('chyby');
  const zamek = LockService.getScriptLock();
  zamek.waitLock(20000);
  try {
    const ulozeno = nacti();
    let vysledek = ulozeno;
    if (data) {
      vysledek = ulozeno ? sloucit(ulozeno, data) : data;
      if (JSON.stringify(vysledek) !== JSON.stringify(ulozeno)) {
        uloz(vysledek);
        prehled(vysledek);
        try { zajistiSpousteni(); } catch (err) { console.log(err); }
      }
    }
    return vystup({data: vysledek});
  } finally {
    zamek.releaseLock();
  }
}

function sloucit(a, b) {
  const out = Object.assign({}, a);
  const sm = Object.assign({}, a.smazane || {});
  Object.keys(b.smazane || {}).forEach(k => { if (!(sm[k] >= b.smazane[k])) sm[k] = b.smazane[k]; });
  out.smazane = sm;
  KOLEKCE.forEach(c => {
    const m = new Map();
    (a[c] || []).forEach(x => m.set(x.id, x));
    (b[c] || []).forEach(x => { const y = m.get(x.id); if (!y || (x.u || 0) > (y.u || 0)) m.set(x.id, x); });
    out[c] = Array.from(m.values()).filter(x => !(sm[c + ':' + x.id] >= (x.u || 0)));
  });
  if ((b.nu || 0) > (a.nu || 0)) { out.dopredu = b.dopredu; out.ucet = b.ucet; out.nu = b.nu; }
  out.verze = Math.max(a.verze || 0, b.verze || 0);
  return out;
}

function list(nazev) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return ss.getSheetByName(nazev) || ss.insertSheet(nazev);
}

function nacti(nazev) {
  const sh = list(nazev || 'data');
  const n = sh.getLastRow();
  if (!n) return null;
  const text = sh.getRange(1, 1, n, 1).getValues().map(r => r[0]).join('');
  return text ? JSON.parse(text) : null;
}

function uloz(data, nazev) {
  const sh = list(nazev || 'data');
  const text = JSON.stringify(data);
  const kusy = [];
  for (let i = 0; i < text.length; i += 40000) kusy.push([text.slice(i, i + 40000)]);
  sh.clear();
  sh.getRange(1, 1, kusy.length, 1).setNumberFormat('@').setValues(kusy);
  if (!sh.isSheetHidden()) sh.hideSheet();
}

// Čitelný přehled revizí na listu „Přehled“ (jen pro čtení, aplikace ho nepoužívá).
function prehled(d) {
  const sh = list('Přehled');
  const obj = {}, jed = {}, tech = {};
  (d.objekty || []).forEach(o => { obj[o.id] = o.nazev; (o.jednotky || []).forEach(j => { jed[j.id] = j.nazev; }); });
  (d.technici || []).forEach(t => { tech[t.id] = t; });
  const pridej = (s, m) => {
    if (!s) return '';
    const p = s.split('-').map(Number), x = new Date(p[0], p[1] - 1 + m, p[2]);
    if (x.getDate() !== p[2]) x.setDate(0);
    return x;
  };
  const radky = (d.revize || []).map(r => {
    const t = tech[r.technik] || {};
    return [obj[r.objekt] || '', r.jednotka ? (jed[r.jednotka] || '') : 'společné prostory', r.nazev,
      r.posledni ? pridej(r.posledni, 0) : '', r.posledni ? pridej(r.posledni, r.interval) : '', r.interval,
      t.jmeno || '', t.tel || '', t.email || ''];
  });
  radky.sort((a, b) => (a[4] || new Date(0)) - (b[4] || new Date(0)));
  sh.clear();
  const hlavicka = ['Nemovitost', 'Kde', 'Revize', 'Poslední', 'Příští', 'Interval (měs.)', 'Revizák', 'Telefon', 'E-mail'];
  sh.getRange(1, 1, 1, hlavicka.length).setValues([hlavicka]).setFontWeight('bold');
  if (radky.length) {
    sh.getRange(2, 1, radky.length, hlavicka.length).setValues(radky);
    sh.getRange(2, 4, radky.length, 2).setNumberFormat('d. m. yyyy');
  }
  sh.setFrozenRows(1);
}

function vystup(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// ---- Upozornění v Google kalendáři ----

// Při první změně dat zapne hodinové spouštění a jednou spustí kalendář hned.
function zajistiSpousteni() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('spousteni')) return;
  ScriptApp.newTrigger('kalendar').timeBased().everyHours(1).create();
  ScriptApp.newTrigger('kalendar').timeBased().after(60 * 1000).create();
  props.setProperty('spousteni', '1');
}

function datum(s) { const p = s.split('-').map(Number); return new Date(p[0], p[1] - 1, p[2]); }
function pridejMesice(s, m) {
  const p = s.split('-').map(Number), x = new Date(p[0], p[1] - 1 + m, 1);
  const posledni = new Date(x.getFullYear(), x.getMonth() + 1, 0).getDate();
  x.setDate(Math.min(p[2], posledni));
  return x;
}
function iso(d) { return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
function cz(d) { return d.getDate() + '. ' + (d.getMonth() + 1) + '. ' + d.getFullYear(); }

function kalendar() {
  const zamek = LockService.getScriptLock();
  if (!zamek.tryLock(30000)) return;
  try {
    const d = nacti();
    if (!d) return;
    const mapa = nacti('kalendar') || {};
    const cal = CalendarApp.getDefaultCalendar();
    const dopredu = d.dopredu || 60;
    const obj = {}, jed = {}, tech = {};
    (d.objekty || []).forEach(o => { obj[o.id] = o; (o.jednotky || []).forEach(j => { jed[j.id] = j.nazev; }); });
    (d.technici || []).forEach(t => { tech[t.id] = t; });
    const dnes = new Date(); dnes.setHours(0, 0, 0, 0);
    const smaz = ids => (ids || []).forEach(id => { try { const e = cal.getEventById(id); if (e) e.deleteEvent(); } catch (err) {} });
    const udalost = (den, nazev, popis) => {
      const z = new Date(den); z.setHours(9, 0, 0, 0);
      const k = new Date(z); k.setMinutes(15);
      const e = cal.createEvent(nazev, z, k, {description: popis});
      e.removeAllReminders(); e.addPopupReminder(0);
      e.setColor(CalendarApp.EventColor.PALE_GREEN);
      return e.getId();
    };
    const platne = {};
    let vytvoreno = 0;
    (d.revize || []).forEach(r => {
      if (!r.posledni || vytvoreno >= 40) { if (r.posledni) platne[r.id] = 1; return; }
      platne[r.id] = 1;
      const termin = pridejMesice(r.posledni, r.interval);
      const klic = iso(termin) + '|' + dopredu + '|n3';
      if (mapa[r.id] && mapa[r.id].k === klic) return;
      if (mapa[r.id]) smaz(mapa[r.id].ids);
      const o = obj[r.objekt] || {};
      const kde = (o.nazev || '') + ' · ' + (r.jednotka ? (jed[r.jednotka] || '') : ((o.jednotky || []).length ? 'společné prostory' : 'celý dům'));
      const t = tech[r.technik] || {};
      const popis = 'Termín revize: ' + cz(termin) + '\n' + kde +
        (t.jmeno ? '\nRevizák: ' + t.jmeno + (t.firma ? ' (' + t.firma + ')' : '') : '') +
        (t.tel ? '\nTel: ' + t.tel : '') + (t.email ? '\nE-mail: ' + t.email : '') +
        '\n\nAplikace: https://krahulec-code.github.io/revize/';
      const ids = [];
      const pred = new Date(termin); pred.setDate(pred.getDate() - dopredu);
      if (termin < dnes) {
        ids.push(udalost(dnes, kde + ' – revize po termínu: ' + r.nazev + ' (konec ' + cz(termin) + ')', popis));
      } else {
        ids.push(udalost(pred < dnes ? dnes : pred, kde + ' – konec revize: ' + r.nazev + ' (' + cz(termin) + ')', popis));
        ids.push(udalost(termin, kde + ' – dnes konec revize: ' + r.nazev, popis));
      }
      mapa[r.id] = {k: klic, ids: ids};
      vytvoreno += ids.length;
    });
    Object.keys(mapa).forEach(id => { if (!platne[id]) { smaz(mapa[id].ids); delete mapa[id]; } });
    uloz(mapa, 'kalendar');
    try { prejmenujStare(); } catch (err) { console.log(err); }
  } finally {
    zamek.releaseLock();
  }
}

// Každou hodinu: převede názvy událostí revizí ze starších tvarů na „místo – konec revize: revize“ a nastaví jim šalvějovou barvu.
function prejmenujStare() {
  const cal = CalendarApp.getDefaultCalendar();
  const od = new Date(); od.setFullYear(od.getFullYear() - 1);
  const doo = new Date(); doo.setFullYear(doo.getFullYear() + 10);
  const BARVA = CalendarApp.EventColor.PALE_GREEN;
  const VZORY = [
    [/^Objednat: (.+) – (.+)$/, m => m[2] + ' – konec revize: ' + m[1]],
    [/^Objednat revizi: (.+) – (.+) \(do (.+)\)$/, m => m[2] + ' – konec revize: ' + m[1] + ' (' + m[3] + ')'],
    [/^(.+) – objednat: (.+) \(do (.+)\)$/, m => m[1] + ' – konec revize: ' + m[2] + ' (' + m[3] + ')'],
    [/^(.+) – objednat: (.+)$/, m => m[1] + ' – konec revize: ' + m[2]],
    [/^(.+) – dnes končí: (.+)$/, m => m[1] + ' – dnes konec revize: ' + m[2]],
    [/^(.+) – po termínu: (.+)$/, m => m[1] + ' – revize po termínu: ' + m[2]]
  ];
  let n = 0, b = 0;
  cal.getEvents(od, doo).forEach(e => {
    let t = e.getTitle();
    for (const [re, f] of VZORY) { const m = t.match(re); if (m) { t = f(m); e.setTitle(t); n++; break; } }
    if (/ – (konec revize|dnes konec revize|revize po termínu): /.test(t) && e.getColor() !== BARVA) { e.setColor(BARVA); b++; }
  });
  console.log('Přejmenováno: ' + n + ', obarveno: ' + b);
}
