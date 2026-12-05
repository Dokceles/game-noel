/**
 * GAME · La Grande Roue de Noël 2026 — serveur Google Apps Script
 * Stocke les tirages dans une feuille Google Sheets (onglets Gagnants, Stock, Adhérents, Archives).
 * Le tirage est fait ICI (côté serveur) : le stock est commun à tous les téléphones et ordinateurs.
 * Les actions d'administration exigent le code admin (vérifié par empreinte SHA-256, jamais stocké en clair).
 */
const ADMIN_HASH = 'babfbdecfa2e714169a88e91b7a0134acd1067edca1409d9eb1ec0410a313779';
const SALT = 'GAME-noel-2026::';
const TZ = 'Europe/Paris';
const PRIZES = [
  { id: 'tasse',    name: 'Tasse de Noël',     total: 48 },
  { id: 'bonnet',   name: 'Bonnet de Noël',    total: 10 },
  { id: 'sucettes', name: 'Lot de 4 sucettes', total: 30 },
  { id: 'lindor',   name: '2 boules Lindor',   total: 12 },
  { id: 'boite',    name: 'Boîte de biscuits de Noël', total: 2 },
  { id: 'mystery',  name: 'Mystery Box',       total: 1 }
];
const LOSE = { id: 'perdu', name: 'Merry Christmas — merci pour ta participation' };
// Probabilités (adhérent / non-adhérent = don de 5 €). Le reste va aux « autres cadeaux », tirés selon le stock.
const ODDS = { member: { mystery: 0.40, perdu: 0.10 }, guest: { mystery: 0.10, perdu: 0.70 } };
const OPEN_AT = new Date('2026-12-11T15:30:00Z'); // vendredi 11/12/2026 16h30 (Paris)
const HEAD = ['ID', 'Date', 'Heure', 'Participant', 'Statut', 'Don (€)', 'Lot', 'Lot ID', 'Horodatage'];

/* ---------- Feuille ---------- */
function book_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('SHEET_ID');
  if (id) { try { return SpreadsheetApp.openById(id); } catch (e) {} }
  const ss = SpreadsheetApp.create('GAME · Roue de Noël 2026 — Tirages');
  props.setProperty('SHEET_ID', ss.getId());
  const g = ss.getSheets()[0];
  g.setName('Gagnants');
  g.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold').setBackground('#b3122e').setFontColor('#ffffff');
  g.setFrozenRows(1); g.hideColumns(9);
  const s = ss.insertSheet('Stock');
  s.getRange(1, 1, 1, 5).setValues([['Lot ID', 'Lot', 'Stock initial (modifiable)', 'Gagnés', 'Restant']])
    .setFontWeight('bold').setBackground('#0f4a32').setFontColor('#ffffff');
  PRIZES.forEach((p, i) => {
    const r = i + 2;
    s.getRange(r, 1, 1, 5).setValues([[p.id, p.name, p.total, '', '']]);
    s.getRange(r, 4).setFormula('=COUNTIF(Gagnants!H:H,"' + p.id + '")');
    s.getRange(r, 5).setFormula('=C' + r + '-D' + r);
  });
  s.setFrozenRows(1);
  const a = ss.insertSheet('Adhérents');
  a.getRange(1, 1, 1, 2).setValues([['Nom et prénom (un par ligne)', 'Laisser vide = tout le monde peut jouer']])
    .setFontWeight('bold').setBackground('#e2b75a');
  a.setFrozenRows(1); a.setColumnWidth(1, 280);
  return ss;
}
function sheet_(name) { return book_().getSheetByName(name); }

/* ---------- Utilitaires ---------- */
function clean_(s) { return String(s || '').trim().replace(/\s+/g, ' ').slice(0, 60); }
function key_(s) { return clean_(s).toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9 ]/g, ''); }
function hash_(code) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, SALT + String(code || ''), Utilities.Charset.UTF_8);
  return bytes.map(b => ('0' + (b & 0xff).toString(16)).slice(-2)).join('');
}
function isAdmin_(code) { return !!code && hash_(code) === ADMIN_HASH; }
function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function ensureStock_() {
  const s = sheet_('Stock');
  PRIZES.forEach((p, i) => {
    const r = i + 2;
    if (String(s.getRange(r, 1).getValue()) !== p.id) {
      s.getRange(r, 1, 1, 3).setValues([[p.id, p.name, p.total]]);
      s.getRange(r, 4).setFormula('=COUNTIF(Gagnants!H:H,"' + p.id + '")');
      s.getRange(r, 5).setFormula('=C' + r + '-D' + r);
    }
  });
}
function totals_() {
  ensureStock_();
  const s = sheet_('Stock'), v = s.getRange(2, 1, PRIZES.length, 3).getValues(), t = {};
  PRIZES.forEach(p => t[p.id] = p.total);
  v.forEach(r => { if (t.hasOwnProperty(r[0])) t[r[0]] = Math.max(0, Number(r[2]) || 0); });
  return t;
}
function winners_() {
  const g = sheet_('Gagnants'), n = g.getLastRow();
  if (n < 2) return [];
  return g.getRange(2, 1, n - 1, HEAD.length).getValues().filter(r => r[0]).map(r => ({
    id: String(r[0]), name: String(r[3]), don: r[4] === 'Non-adhérent', prize: String(r[7]),
    at: r[8] ? String(r[8]) : new Date().toISOString()
  })).reverse();
}
function members_() {
  const a = sheet_('Adhérents'), n = a.getLastRow();
  if (n < 2) return [];
  return a.getRange(2, 1, n - 1, 1).getValues().map(r => clean_(r[0])).filter(Boolean);
}
function state_(admin) {
  const t = totals_(), w = winners_(), stock = {};
  PRIZES.forEach(p => stock[p.id] = t[p.id]);
  w.forEach(x => { if (stock.hasOwnProperty(x.prize)) stock[x.prize]--; });
  Object.keys(stock).forEach(k => stock[k] = Math.max(0, stock[k]));
  const m = members_();
  const o = { ok: true, stock: stock, totals: t, winners: w, membersRequired: m.length > 0, admin: !!admin };
  if (admin) { o.members = m; o.sheetUrl = book_().getUrl(); }
  return o;
}

/* ---------- API ---------- */
function doGet(e) {
  try { return out_(state_(isAdmin_(e && e.parameter && e.parameter.code))); }
  catch (err) { return out_({ ok: false, error: String(err) }); }
}

function doPost(e) {
  let body = {};
  try { body = JSON.parse((e && e.postData && e.postData.contents) || '{}'); } catch (x) {}
  const admin = isAdmin_(body.code);
  if (body.code && !admin) { Utilities.sleep(1500); return out_({ ok: false, error: 'Code incorrect.' }); }
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    switch (body.action) {
      case 'state': return out_(state_(admin));
      case 'login': return out_(admin ? state_(true) : { ok: false, error: 'Code incorrect.' });
      case 'spin':  return out_(spin_(body, admin));
      case 'undo':  if (!admin) break; return out_(undo_());
      case 'remove':if (!admin) break; return out_(remove_(body.id));
      case 'reset': if (!admin) break; return out_(reset_());
      case 'members': if (!admin) break; return out_(setMembers_(body.members));
      case 'stock': if (!admin) break; return out_(setStock_(body.totals));
      default: return out_({ ok: false, error: 'Action inconnue.' });
    }
    return out_({ ok: false, error: 'Code administrateur requis.' });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (x) {}
  }
}

function spin_(b, admin) {
  if (!admin && new Date() < OPEN_AT) return { ok: false, error: 'Le tirage ouvre vendredi 11 décembre à 16h30 ⏳' };
  const name = clean_(b.name);
  if (name.length < 2) return { ok: false, error: 'Entre ton nom et prénom.' };
  const don = !!b.don;
  if (don && !admin) return { ok: false, error: 'Le don de 5 € se valide au stand GAME.' };
  const k = key_(name);
  const w = winners_();
  if (w.some(x => key_(x.name) === k)) return { ok: false, error: name + ' a déjà gagné un lot 🎁' };
  const m = members_();
  if (!don && !admin && m.length && !m.some(x => key_(x) === k)) {
    return { ok: false, error: 'Nom introuvable dans la liste des adhérents GAME. Vérifie l’orthographe ou passe au stand (non-adhérents : don de 5 €).' };
  }
  const st = state_(false).stock;
  const total = PRIZES.reduce((a, p) => a + st[p.id], 0);
  if (total <= 0) return { ok: false, error: 'Tous les lots ont été distribués 🎄' };
  const prize = draw_(st, don);
  const now = new Date(), id = Utilities.getUuid().slice(0, 8);
  sheet_('Gagnants').appendRow([id, Utilities.formatDate(now, TZ, 'dd/MM/yyyy'), Utilities.formatDate(now, TZ, 'HH:mm:ss'),
    name, don ? 'Non-adhérent' : 'Adhérent', don ? 5 : 0, prize.name, prize.id, now.toISOString()]);
  const s = state_(admin); s.prize = prize.id; s.id = id; s.name = name; s.don = don;
  return s;
}
/** Tirage : catégorie (Mystery / perdu / autres cadeaux) selon le profil, puis lot selon le stock restant. */
function draw_(st, guest) {
  const o = guest ? ODDS.guest : ODDS.member;
  const others = PRIZES.filter(p => p.id !== 'mystery' && st[p.id] > 0);
  const othersLeft = others.reduce((a, p) => a + st[p.id], 0);
  let wM = o.mystery, wL = o.perdu, wO = 1 - o.mystery - o.perdu;
  if (!(st.mystery > 0)) { if (othersLeft > 0) wO += wM; else wL += wM; wM = 0; }
  if (othersLeft <= 0) { if (wM > 0) wM += wO; else wL += wO; wO = 0; }
  let r = Math.random() * (wM + wL + wO);
  if ((r -= wM) < 0) return PRIZES.filter(p => p.id === 'mystery')[0];
  if ((r -= wL) < 0) return LOSE;
  let k = Math.floor(Math.random() * othersLeft);
  for (const p of others) { k -= st[p.id]; if (k < 0) return p; }
  return others[others.length - 1];
}
function undo_() {
  const g = sheet_('Gagnants'), n = g.getLastRow();
  if (n >= 2) g.deleteRow(n);
  return state_(true);
}
function remove_(id) {
  const g = sheet_('Gagnants'), n = g.getLastRow();
  if (n >= 2) {
    const ids = g.getRange(2, 1, n - 1, 1).getValues();
    for (let i = ids.length - 1; i >= 0; i--) if (String(ids[i][0]) === String(id)) { g.deleteRow(i + 2); break; }
  }
  return state_(true);
}
function reset_() {
  const ss = book_(), g = ss.getSheetByName('Gagnants'), n = g.getLastRow();
  if (n >= 2) {
    const arch = g.copyTo(ss).setName('Archive ' + Utilities.formatDate(new Date(), TZ, 'dd-MM HH\'h\'mm ss'));
    arch.showColumns(9);
    g.deleteRows(2, n - 1);
  }
  return state_(true);
}
function setMembers_(list) {
  const a = sheet_('Adhérents'), n = a.getLastRow();
  if (n >= 2) a.getRange(2, 1, n - 1, 1).clearContent();
  const seen = {}, rows = [];
  (list || []).map(clean_).filter(Boolean).forEach(x => { const k = key_(x); if (!seen[k]) { seen[k] = 1; rows.push([x]); } });
  if (rows.length) a.getRange(2, 1, rows.length, 1).setValues(rows);
  return state_(true);
}
function setStock_(t) {
  const s = sheet_('Stock');
  PRIZES.forEach((p, i) => { if (t && t.hasOwnProperty(p.id)) s.getRange(i + 2, 3).setValue(Math.max(0, Number(t[p.id]) || 0)); });
  return state_(true);
}

/** À lancer une fois depuis l'éditeur (bouton Exécuter) pour créer la feuille et autoriser le script. */
function setup() { const ss = book_(); Logger.log('Feuille : ' + ss.getUrl()); }
