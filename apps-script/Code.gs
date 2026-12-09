/**
 * Úložiště dat pro aplikaci Revize (https://krahulec-code.github.io/revize/).
 * Vložit do tabulky „Revize data“ na účtu pronajembyty@gmail.com přes Rozšíření → Apps Script.
 * @OnlyCurrentDoc
 */
const KLIC = 'SEM_VLOZ_KLIC';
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
  if (klic !== KLIC) return vystup({chyba: 'klic'});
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

function nacti() {
  const sh = list('data');
  const n = sh.getLastRow();
  if (!n) return null;
  const text = sh.getRange(1, 1, n, 1).getValues().map(r => r[0]).join('');
  return text ? JSON.parse(text) : null;
}

function uloz(data) {
  const sh = list('data');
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
