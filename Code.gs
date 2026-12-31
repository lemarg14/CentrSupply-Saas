/**
 * Centr Supply Ops — back-end Google Sheets
 * ------------------------------------------------------------
 * 1. Ouvre ta Google Sheet > Extensions > Apps Script, colle ce fichier.
 * 2. Exécute la fonction setup() une fois (autorise l'accès) :
 *    elle crée les onglets et affiche ta CLÉ D'ACCÈS dans le journal.
 * 3. Déployer > Nouveau déploiement > Application Web
 *    - Exécuter en tant que : Moi
 *    - Qui a accès : Tout le monde
 *    Copie l'URL qui finit par /exec et colle-la dans Réglages de l'app.
 * Après chaque modification de ce script : Déployer > Gérer les déploiements
 * > modifier > Nouvelle version (sinon l'ancienne version reste en ligne).
 */

const SCHEMA = {
  clients:    ['id','nom','type','contact','telephone','email','prix_prep','prix_upsell','prix_retour','prix_palette','prix_bac','grille','emballage','consignes','portail','notes','actif','created','updated'],
  produits:   ['id','client_id','sku','nom','emplacement','prix','cout','seuil','delai','couverture','fefo','actif','created','updated','poids_g'],
  commandes:  ['id','numero','date','client_id','destinataire','lignes','ups','emb','statut','date_exp','transporteur','suivi','etiquette','montant','paiement','montant_paye','date_paiement','photos','notes','created','updated','liv_adresse','liv_adresse2','liv_cp','liv_ville','liv_pays','liv_tel','canal','liv_mode','transp_impose','poids_g','cout_port'],
  retours:    ['id','dossier','date','client_id','commande_id','produit_id','qte','motif','etat','decision','notes','created','updated'],
  mouvements: ['id','date','produit_id','type','qte','lot','dlc','note','created','updated'],
  frais:      ['id','date','client_id','libelle','qte','pu','montant','paiement','montant_paye','date_paiement','auto','notes','created','updated'],
  stockage:   ['id','date','client_id','type','qte','note','created','updated'],
  provisions: ['id','date','client_id','type','sens','montant','ref','note','created','updated'],
  parametres: ['id','valeur','created','updated'],
  tournees:   ['id','date','chauffeur','vehicule','secteur','statut','cout','km','notes','created','updated'],
  livraisons: ['id','numero_ctr','commande_id','client_id','tournee_id','ordre','statut','date_statut','motif_echec','tentative','photo','gps','prix','jeton_suivi','notes','created','updated','historique'],
  journal:    ['id','date','user','sheet','ref','action','created','updated']
};
// Champs date au format AAAA-MM-JJ
const VERSION = 30; // lue par l'app : elle prévient si ce script n'est pas à jour
const JOURNAL_MAX = 1500; // nb max de lignes d'historique renvoyées à l'app
// Colonnes laissées telles quelles (dates -> vraies dates dans la Sheet)
const RAW_FIELDS = ['date', 'date_paiement', 'date_exp', 'dlc'];

/** À lancer une fois (et à relancer sans risque si tu ajoutes des colonnes). */
function setup() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  Object.keys(SCHEMA).forEach(function (name) {
    const sh = ss.getSheetByName(name) || ss.insertSheet(name);
    const hdr = SCHEMA[name];
    const lastCol = Math.max(sh.getLastColumn(), 1);
    const cur = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
    if (cur.join('') === '') {
      sh.getRange(1, 1, 1, hdr.length).setValues([hdr]);
    } else {
      hdr.forEach(function (h) {
        if (cur.indexOf(h) < 0) sh.getRange(1, sh.getLastColumn() + 1).setValue(h);
      });
    }
    sh.getRange(1, 1, 1, sh.getLastColumn()).setFontWeight('bold').setBackground('#e2ede7');
    sh.setFrozenRows(1);
  });
  const props = PropertiesService.getScriptProperties();
  let token = props.getProperty('TOKEN');
  if (!token) {
    token = Utilities.getUuid().replace(/-/g, '');
    props.setProperty('TOKEN', token);
  }
  DriveApp.getRootFolder(); // autorise l'accès à Google Drive (photos des colis)
  Logger.log('✅ Onglets prêts. CLÉ D\'ACCÈS à coller dans l\'app : ' + token);
}

/** Pour changer de clé (si elle a fuité) : lance-la puis colle la nouvelle dans l'app. */
function nouvelleCle() {
  const token = Utilities.getUuid().replace(/-/g, '');
  PropertiesService.getScriptProperties().setProperty('TOKEN', token);
  Logger.log('Nouvelle clé : ' + token);
}

function doGet() {
  return out({ ok: true, service: 'Centr Supply Ops' });
}

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); }
  catch (err) { return out({ ok: false, error: 'Requête invalide' }); }
  const token = PropertiesService.getScriptProperties().getProperty('TOKEN');
  if (!token) return out({ ok: false, error: 'Lance d\'abord setup() dans Apps Script' });
  // Lien client en lecture seule : n'expose que les données de ce client
  if (body.action === 'portal') {
    try { return out({ ok: true, data: portal(body.portail) }); }
    catch (err) { return out({ ok: false, error: String(err && err.message || err) }); }
  }
  // Suivi public d'un colis : ouvert par un jeton long et aléatoire, jamais par le numéro CTR
  if (body.action === 'suivi') {
    try { return out(suivi(body.jeton)); }
    catch (err) { return out({ ok: false, error: 'introuvable' }); }
  }
  if (body.token !== token) return out({ ok: false, error: 'Clé d\'accès invalide' });
  try {
    switch (body.action) {
      case 'ping': return out({ ok: true, v: VERSION });
      case 'all':  return out({ ok: true, v: VERSION, data: readAll(), now: new Date().toISOString() });
      case 'since': return out(readSince(body.since));
      case 'bulk': return out(Object.assign({ ok: true }, bulk(body.ops || [])));
      case 'ctr': return out(creerCtr(body.items || []));
      case 'photo': return out({ ok: true, data: savePhoto(body) });
      default:     return out({ ok: false, error: 'Action inconnue' });
    }
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}

/** Photo d'un colis -> Google Drive : Centr Supply — Photos colis / <client> / <AAAA-MM> / <n°>_<date>.jpg */
function savePhoto(b) {
  if (!b.data) throw new Error('Photo vide');
  const props = PropertiesService.getScriptProperties();
  let root = null;
  const rid = props.getProperty('PHOTO_DIR');
  if (rid) { try { root = DriveApp.getFolderById(rid); if (root.isTrashed()) root = null; } catch (e) { root = null; } }
  if (!root) { root = DriveApp.createFolder('Centr Supply — Photos colis'); props.setProperty('PHOTO_DIR', root.getId()); }
  const sub = function (parent, name) { const it = parent.getFoldersByName(name); return it.hasNext() ? it.next() : parent.createFolder(name); };
  const t = String(b.t || new Date().toISOString());
  const folder = sub(sub(root, String(b.client || 'Sans client').slice(0, 80)), t.slice(0, 7));
  const name = String(b.numero || 'commande').replace(/[\\/:*?"<>|#]/g, '') + '_' + t.slice(0, 16).replace(/[:T]/g, '-') + '_' + String(b.k || '').slice(-5) + '.jpg';
  const f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(b.data), 'image/jpeg', name));
  f.setDescription('Commande ' + b.numero + ' · ' + b.client + ' · ' + t + (b.u ? ' · ' + b.u : ''));
  return { id: f.getId(), url: f.getUrl() };
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/** Lit un onglet. Le journal (historique) n'est lu que sur ses dernières lignes : il grossit sans fin et ralentissait toute la synchro. */
function readSheet(ss, tz, name, filter) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 2) return { rows: [], ids: [] };
  const last = sh.getLastRow(), lastCol = sh.getLastColumn();
  const first = name === 'journal' ? Math.max(2, last - JOURNAL_MAX + 1) : 2;
  const hdr = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
  const v = sh.getRange(first, 1, last - first + 1, lastCol).getValues();
  const iu = hdr.indexOf('updated');
  const ids = [], rows = [];
  v.forEach(function (r) {
    if (r[0] === '' || r[0] === null) return;
    ids.push(String(r[0]));
    if (filter && iu >= 0 && !(String(r[iu]) >= filter)) return;
    const o = {};
    hdr.forEach(function (h, i) {
      if (!h) return;
      let x = r[i];
      if (x instanceof Date) x = h === 'date' && name === 'journal' ? x.toISOString() : Utilities.formatDate(x, tz, 'yyyy-MM-dd');
      o[h] = x;
    });
    rows.push(o);
  });
  return { rows: rows, ids: ids };
}

function readAll() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone();
  const res = {};
  Object.keys(SCHEMA).forEach(function (name) { res[name] = readSheet(ss, tz, name, null).rows; });
  return res;
}

/** Synchro rapide : uniquement les lignes modifiées depuis la dernière synchro (+ la liste des id pour repérer les suppressions). */
function readSince(since) {
  const t = Date.parse(since);
  if (!since || isNaN(t)) return { ok: true, v: VERSION, data: readAll(), now: new Date().toISOString() };
  const now = new Date().toISOString();
  const from = new Date(t - 5 * 60000).toISOString(); // marge de 5 min
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const tz = ss.getSpreadsheetTimeZone();
  const data = {}, ids = {};
  Object.keys(SCHEMA).forEach(function (name) {
    const r = readSheet(ss, tz, name, from);
    data[name] = r.rows;
    if (name !== 'journal') ids[name] = r.ids;
  });
  return { ok: true, v: VERSION, data: data, ids: ids, now: now };
}

/** Lien client : jamais d'adresse, de téléphone ni de coût de port. */
function sansPerso(o) {
  const r = {};
  Object.keys(o).forEach(function (k) { if (['liv_adresse', 'liv_adresse2', 'liv_tel', 'cout_port'].indexOf(k) < 0) r[k] = o[k]; });
  return r;
}

/** Page de suivi : uniquement le numéro, les étapes datées et la ville. Rien d'autre ne doit sortir d'ici. */
function suivi(jeton) {
  jeton = String(jeton || '');
  const non = { ok: false, error: 'introuvable' };
  if (!/^[0-9a-z]{32,64}$/i.test(jeton)) return non;
  const ss = SpreadsheetApp.getActiveSpreadsheet(), tz = ss.getSpreadsheetTimeZone();
  if (!ss.getSheetByName('livraisons')) return non;
  const l = readSheet(ss, tz, 'livraisons', null).rows.filter(function (x) { return String(x.jeton_suivi) === jeton; })[0];
  if (!l) return non;
  const c = readSheet(ss, tz, 'commandes', null).rows.filter(function (x) { return x.id === l.commande_id; })[0];
  let h = []; try { h = JSON.parse(l.historique || '[]'); } catch (e) {}
  const connus = ['cree', 'charge', 'en_livraison', 'livre', 'echec', 'retour'];
  return { ok: true, data: { numero: String(l.numero_ctr), ville: String(c && c.liv_ville || ''),
    etapes: h.filter(function (e) { return e && connus.indexOf(e.s) >= 0; }).map(function (e) { return { s: String(e.s), t: String(e.t) }; }) } };
}

function portal(tok) {
  tok = String(tok || '');
  if (tok.length < 16) throw new Error('Lien invalide');
  const all = readAll();
  const c = all.clients.filter(function (x) { return String(x.portail) === tok; })[0];
  if (!c) throw new Error('Ce lien a été désactivé ou n\'existe pas.');
  const cid = String(c.id);
  const mine = function (x) { return String(x.client_id) === cid; };
  const commandes = all.commandes.filter(mine);
  const own = all.produits.filter(mine);
  const ids = {}; own.forEach(function (p) { ids[String(p.id)] = 1; });
  const used = {};
  commandes.forEach(function (o) { try { JSON.parse(o.lignes || '[]').forEach(function (l) { used[String(l.p)] = 1; }); } catch (e) {} });
  const produits = own.concat(all.produits.filter(function (p) { return !ids[String(p.id)] && used[String(p.id)]; })
    .map(function (p) { return { id: p.id, client_id: p.client_id, nom: p.nom, sku: p.sku, actif: p.actif }; }));
  return {
    clients: [{ id: c.id, nom: c.nom, type: c.type, prix_prep: c.prix_prep, prix_upsell: c.prix_upsell, prix_retour: c.prix_retour, prix_palette: c.prix_palette, prix_bac: c.prix_bac, grille: c.grille, emballage: c.emballage, consignes: c.consignes, actif: true }],
    produits: produits,
    commandes: commandes.map(sansPerso),
    retours: all.retours.filter(mine),
    mouvements: all.mouvements.filter(function (m) { return ids[String(m.produit_id)]; }),
    frais: all.frais.filter(mine),
    provisions: (all.provisions || []).filter(mine),
    stockage: (all.stockage || []).filter(mine),
    parametres: all.parametres.filter(function (x) { return x.id === 'prix'; }),
    journal: []
  };
}

/**
 * Numéros d'étiquette Centr (CTR-000001) : créés ici, sous verrou, pour ne jamais donner deux fois le même.
 * Une commande n'a qu'un seul numéro : un double clic ou un renvoi redonne le numéro déjà créé.
 */
function creerCtr(items) {
  const lock = LockService.getScriptLock();
  lock.waitLock(45000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet(), tz = ss.getSpreadsheetTimeZone(), now = new Date().toISOString();
    const shL = ensureSheet(ss, 'livraisons'), shC = ensureSheet(ss, 'commandes');
    const hdr = function (sh) { return sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String); };
    const hL = hdr(shL), hC = hdr(shC), props = PropertiesService.getScriptProperties();
    const livs = readSheet(ss, tz, 'livraisons', null).rows, par = {};
    let seq = Number(props.getProperty('CTR_SEQ')) || 0;
    livs.forEach(function (l) { par[String(l.commande_id)] = l; const m = /^CTR-(\d+)$/.exec(String(l.numero_ctr)); if (m) seq = Math.max(seq, Number(m[1])); });
    const n = shC.getLastRow(), ids = {};
    if (n > 1) shC.getRange(2, 1, n - 1, 1).getValues().forEach(function (r, i) { ids[String(r[0])] = i + 2; });
    const rows = [], neuf = [], erreurs = [];
    items.slice(0, 200).forEach(function (it) {
      const cid = String(it.id);
      if (par[cid]) { rows.push(par[cid]); return; }
      const lig = ids[cid];
      if (!lig) { erreurs.push({ id: cid, error: 'commande pas encore dans la Sheet' }); return; }
      const c = shC.getRange(lig, 1, 1, hC.length).getValues()[0], val = function (h) { return String(c[hC.indexOf(h)]); };
      if (val('suivi').trim()) { erreurs.push({ id: cid, error: 'a déjà un suivi (' + val('transporteur') + ')' }); return; }
      seq++;
      const l = { id: 'liv_' + cid, numero_ctr: 'CTR-' + ('00000' + seq).slice(-Math.max(6, String(seq).length)), commande_id: cid, client_id: val('client_id'), tournee_id: '', ordre: '', statut: 'cree', date_statut: now,
        motif_echec: '', tentative: 0, photo: '', gps: '', prix: Number(it.prix) || 0, jeton_suivi: (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 48), notes: '', created: now, updated: now,
        historique: JSON.stringify([{ t: now, s: 'cree', u: String(it.u || '') }]) };
      par[cid] = l; rows.push(l); neuf.push(l);
      [['transporteur', 'Centr'], ['suivi', l.numero_ctr], ['updated', now]].forEach(function (x) { shC.getRange(lig, hC.indexOf(x[0]) + 1).setValue(cell(x[0], x[1])); });
    });
    if (neuf.length) {
      props.setProperty('CTR_SEQ', String(seq));
      shL.getRange(shL.getLastRow() + 1, 1, neuf.length, hL.length).setValues(neuf.map(function (l) { return hL.map(function (h) { return cell(h, l[h]); }); }));
    }
    SpreadsheetApp.flush();
    return { ok: true, rows: rows, erreurs: erreurs };
  } finally {
    lock.releaseLock();
  }
}

/** Historique d'un colis : on réunit les étapes de tous les téléphones. Un envoi en retard n'écrase pas une étape plus récente. */
function fusionHist(ancien, row) {
  const lire = function (x) { try { const a = JSON.parse(x || '[]'); return Array.isArray(a) ? a : []; } catch (e) { return []; } };
  const neuf = lire(row.historique), vu = {}, tout = [], cle = function (e) { return e.t + '|' + e.s; };
  lire(ancien).concat(neuf).forEach(function (e) { if (!vu[cle(e)]) { vu[cle(e)] = 1; tout.push(e); } });
  const rang = tout.map(function (e, i) { return { e: e, i: i }; }).sort(function (a, b) { return a.e.t < b.e.t ? -1 : a.e.t > b.e.t ? 1 : a.i - b.i; }).map(function (x) { return x.e; });
  row.historique = JSON.stringify(rang);
  const der = rang[rang.length - 1];
  if (der && !neuf.some(function (e) { return cle(e) === cle(der); })) ['statut', 'date_statut', 'motif_echec', 'tentative', 'tournee_id'].forEach(function (k) { delete row[k]; });
}

/** Crée l'onglet ou les colonnes manquantes (mises à jour de l'app sans relancer setup). */
function ensureSheet(ss, name) {
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, SCHEMA[name].length).setValues([SCHEMA[name]]).setFontWeight('bold').setBackground('#e2ede7');
    sh.setFrozenRows(1);
    return sh;
  }
  const cur = sh.getRange(1, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0].map(String);
  SCHEMA[name].forEach(function (h) {
    if (cur.indexOf(h) < 0) { sh.getRange(1, sh.getLastColumn() + 1).setValue(h).setFontWeight('bold'); cur.push(h); }
  });
  return sh;
}

function cell(h, v) {
  if (v === undefined || v === null) return '';
  // Texte qui commence par 0, +, =, -, @ : on force le texte (téléphones, SKU, anti-formule)
  if (typeof v === 'string' && RAW_FIELDS.indexOf(h) < 0 && /^[=+\-@0-9]/.test(v)) return "'" + v;
  return v;
}

/**
 * Écritures groupées. Avant : une lecture + une écriture Google Sheets PAR ligne modifiée (très lent).
 * Maintenant : chaque onglet est lu une fois, modifié en mémoire, puis réécrit en un minimum d'appels.
 * La date « updated » est posée par le serveur (horloge fiable pour la synchro rapide).
 * Une modification partielle (p:1) d'une ligne absente n'invente pas de ligne : elle est signalée (missing) et l'app renvoie la ligne complète.
 */
function bulk(ops) {
  const lock = LockService.getScriptLock();
  lock.waitLock(45000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const now = new Date().toISOString();
    const cache = {}, missing = [];
    function ctx(name) {
      if (cache[name]) return cache[name];
      if (!SCHEMA[name]) throw new Error('Onglet inconnu : ' + name);
      const sh = ensureSheet(ss, name);
      const lastCol = sh.getLastColumn();
      const hdr = sh.getRange(1, 1, 1, lastCol).getValues()[0].map(String);
      const n = sh.getLastRow();
      // le journal n'est jamais modifié : on ne lit que ses id récents
      const data = name === 'journal' ? [] : (n > 1 ? sh.getRange(2, 1, n - 1, lastCol).getValues() : []);
      const idx = {};
      data.forEach(function (r, i) { if (r[0] !== '') idx[String(r[0])] = i; });
      return (cache[name] = { sh: sh, hdr: hdr, w: lastCol, data: data, idx: idx, base: data.length, last: n, dirty: {}, del: false, added: [] });
    }
    ops.forEach(function (op) {
      const c = ctx(op.sheet);
      if (op.action === 'upsert') {
        const row = op.row || {};
        if ('updated' in row || c.hdr.indexOf('updated') >= 0) row.updated = now;
        const id = String(row.id);
        if (op.sheet === 'journal') { c.added.push(c.hdr.map(function (h) { return cell(h, row[h]); })); return; }
        const i = c.idx[id];
        if (i !== undefined && c.data[i]) {
          if (op.sheet === 'frais' && !op.p && id.indexOf('fl_') === 0) return; // livraison déjà facturée : un renvoi ne change rien
          if (op.sheet === 'livraisons' && 'historique' in row) fusionHist(c.data[i][c.hdr.indexOf('historique')], row);
          c.hdr.forEach(function (h, k) { if (h && (h in row)) c.data[i][k] = cell(h, row[h]); });
          if (i < c.base) c.dirty[i] = true;
        } else if (op.p) {
          missing.push({ sheet: op.sheet, id: id });
        } else {
          const arr = c.hdr.map(function (h) { return cell(h, row[h]); });
          c.data.push(arr); c.idx[id] = c.data.length - 1;
        }
      } else if (op.action === 'delete') {
        if (op.sheet === 'journal') return;
        const j = c.idx[String(op.id)];
        if (j !== undefined && c.data[j]) { c.data[j] = null; c.del = true; delete c.idx[String(op.id)]; }
      }
    });
    Object.keys(cache).forEach(function (name) {
      const c = cache[name];
      if (name === 'journal') {
        if (c.added.length) c.sh.getRange(c.last + 1, 1, c.added.length, c.w).setValues(c.added);
        return;
      }
      if (c.del) {
        // suppression : on réécrit le bloc compacté, puis on vide les lignes en trop
        const keep = c.data.filter(function (r) { return r; }).map(function (r, i) { return reCell(c.hdr, r); });
        if (keep.length) c.sh.getRange(2, 1, keep.length, c.w).setValues(keep);
        const old = c.last - 1;
        if (old > keep.length) c.sh.getRange(2 + keep.length, 1, old - keep.length, c.w).clearContent();
        return;
      }
      // lignes existantes modifiées : regroupées en blocs contigus (1 écriture par bloc)
      const rows = Object.keys(c.dirty).map(Number).sort(function (a, b) { return a - b; });
      let k = 0;
      while (k < rows.length) {
        let a = rows[k], b = a;
        while (k + 1 < rows.length && rows[k + 1] - b <= 8) { k++; b = rows[k]; }
        const block = [];
        for (let r = a; r <= b; r++) block.push(reCell(c.hdr, c.data[r])); // toujours : sinon « 01000 » redevient 1000
        c.sh.getRange(a + 2, 1, block.length, c.w).setValues(block);
        k++;
      }
      // nouvelles lignes : ajoutées en une fois
      if (c.data.length > c.base) c.sh.getRange(c.last + 1, 1, c.data.length - c.base, c.w).setValues(c.data.slice(c.base));
    });
    SpreadsheetApp.flush();
    return { n: ops.length, missing: missing };
  } finally {
    lock.releaseLock();
  }
}

/** Ligne relue puis réécrite telle quelle : on garde les textes du type 0612… en texte. */
function reCell(hdr, r) {
  return r.map(function (v, k) { return typeof v === 'string' ? cell(hdr[k], v) : v; });
}
