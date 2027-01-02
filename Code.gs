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
const VERSION = 32; // lue par l'app : elle prévient si ce script n'est pas à jour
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

/**
 * Dépannage : mot de passe admin perdu, ou clé partagée coupée par erreur.
 * Lance cette fonction ici : elle redonne une clé d'accès à coller dans l'app (Réglages), puis tu te refais un lien dans « Comptes ».
 */
function reactiverCle() {
  PropertiesService.getScriptProperties().deleteProperty('CLE_OFF');
  nouvelleCle();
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
  // Connexion et invitation : ouvertes, mais protégées par un mot de passe ou un jeton à usage unique
  try {
    if (body.action === 'connexion') return out(connexion(body));
    if (body.action === 'invitation') return out(invitation(body));
    if (body.action === 'invitationOk') return out(invitationOk(body));
  } catch (err) { return out({ ok: false, error: String(err && err.message || err) }); }
  const moi = quiEstLa(body, token);
  if (!moi.ok) return out(moi);
  const droits = DROITS[moi.role] || [];
  if (droits.indexOf(body.action) < 0) return out({ ok: false, error: 'Action non autorisée pour ce compte' });
  const collab = moi.role === 'collab';
  try {
    switch (body.action) {
      case 'ping': return out({ ok: true, v: VERSION, moi: fiche(moi) });
      case 'all':  return out({ ok: true, v: VERSION, moi: fiche(moi), data: collab ? pourCollab(readAll()) : readAll(), now: new Date().toISOString() });
      case 'since': { const j = readSince(body.since); j.moi = fiche(moi); if (collab) { j.data = pourCollab(j.data); if (j.ids) PRIVE_COLLAB.forEach(function (n) { j.ids[n] = []; }); } return out(j); }
      case 'bulk': return out(Object.assign({ ok: true }, bulk(body.ops || [], collab ? moi : null)));
      case 'ctr': return out(creerCtr(body.items || []));
      case 'photo': return out({ ok: true, data: savePhoto(collab ? Object.assign({}, body, { u: moi.nom }) : body) });
      case 'espace': return out({ ok: true, v: VERSION, moi: fiche(moi), data: espace(moi.client_id) });
      case 'deconnexion': return out(deconnexion(body));
      case 'motdepasse': return out(motDePasse(moi, body));
      case 'comptes': return out({ ok: true, comptes: listeComptes(), cleOff: cleOff() });
      case 'compteSauver': return out(compteSauver(body));
      case 'compteLien': return out(compteLien(body.id));
      case 'compteActif': return out(compteActif(moi, body));
      case 'cleCouper': return out(cleCouper(moi));
      default:     return out({ ok: false, error: 'Action inconnue' });
    }
  } catch (err) {
    return out({ ok: false, error: String(err && err.message || err) });
  }
}

/* ============================================================
 * COMPTES (v32)
 * Gardés dans les propriétés privées du script, JAMAIS dans la Sheet ni dans une réponse de l'app.
 * U_<id> = un compte, S_<empreinte du jeton> = une connexion. Le mot de passe n'arrive jamais ici :
 * l'app envoie une clé calculée à partir de lui (PBKDF2), et on n'en garde qu'une empreinte salée.
 * Rôles : admin (tout), collab (préparation, sans prix ni paiement), client (lecture seule de ses données).
 * ============================================================ */
const COMMUN = ['ping', 'deconnexion', 'motdepasse'];
const DROITS = {
  admin: COMMUN.concat(['all', 'since', 'bulk', 'ctr', 'photo', 'comptes', 'compteSauver', 'compteLien', 'compteActif', 'cleCouper']),
  collab: COMMUN.concat(['all', 'since', 'bulk', 'photo']),
  client: COMMUN.concat(['espace'])
};
const SESSION_J = 30, INVIT_J = 7, ESSAIS_MAX = 8;
const P_ = function () { return PropertiesService.getScriptProperties(); };
const cleOff = function () { return P_().getProperty('CLE_OFF') === '1'; };
const jeton_ = function () { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, ''); };
function empreinte(t) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, String(t), Utilities.Charset.UTF_8).map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}
const mail_ = function (x) { return String(x || '').trim().toLowerCase(); };
function comptes_(all) {
  all = all || P_().getProperties();
  return Object.keys(all).filter(function (k) { return k.indexOf('U_') === 0; }).map(function (k) { return JSON.parse(all[k]); });
}
const poser_ = function (c) { P_().setProperty('U_' + c.id, JSON.stringify(c)); };
const parId_ = function (id) { const v = P_().getProperty('U_' + String(id)); if (!v) throw new Error('Compte introuvable'); return JSON.parse(v); };
/** Ce que l'app a le droit de savoir d'un compte : jamais l'empreinte du mot de passe ni celle de l'invitation. */
const fiche = function (c) { return { id: c.id || '', nom: c.nom || '', email: c.email || '', role: c.role, client_id: c.client_id || '' }; };
function verrou_(f) {
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { return f(); } finally { lock.releaseLock(); }
}

/** Qui parle ? Une session de compte, ou l'ancienne clé partagée tant qu'elle n'est pas coupée. */
function quiEstLa(b, token) {
  const non = function (m, a) { return { ok: false, error: m, auth: a }; };
  if (b.session) {
    const all = P_().getProperties(), k = 'S_' + empreinte(b.session), s = all[k] ? JSON.parse(all[k]) : null;
    if (!s || s.x < Date.now()) return non('Votre connexion a expiré. Reconnectez-vous.', 'expire');
    const c = all['U_' + s.u] ? JSON.parse(all['U_' + s.u]) : null;
    if (!c || !c.actif) return non('Cet accès a été coupé.', 'coupe');
    if (s.x - Date.now() < SESSION_J * 432e5) { s.x = Date.now() + SESSION_J * 864e5; P_().setProperty(k, JSON.stringify(s)); } // prolongée tant qu'on s'en sert
    return Object.assign({ ok: true, session: k }, c);
  }
  if (cleOff()) return non('L\'ancienne clé partagée a été coupée. Connectez-vous avec votre compte.', 'cle');
  if (b.token !== token) return non('Clé d\'accès invalide');
  return { ok: true, role: 'admin', id: '', nom: '', cle: true };
}
/** 8 essais ratés par adresse, puis 15 minutes d'attente. */
function essai_(email, rate) {
  const c = CacheService.getScriptCache(), k = 'essai_' + empreinte(email), n = Number(c.get(k)) || 0;
  if (rate) c.put(k, String(n + 1), 900);
  else if (rate === false) c.remove(k);
  else if (n >= ESSAIS_MAX) throw new Error('Trop d\'essais. Attendez 15 minutes, puis réessayez.');
}
const bonneCle_ = function (x) { return /^[0-9a-f]{64}$/.test(String(x || '')); };
const memeCle_ = function (c, cle) { return !!c.h && bonneCle_(cle) && empreinte(c.sel + cle) === c.h; };
function ouvrir_(c) {
  const t = jeton_(), all = P_().getProperties(), now = Date.now();
  Object.keys(all).forEach(function (k) { if (k.indexOf('S_') === 0 && JSON.parse(all[k]).x < now) P_().deleteProperty(k); });
  P_().setProperty('S_' + empreinte(t), JSON.stringify({ u: c.id, x: now + SESSION_J * 864e5 }));
  c.vu = new Date().toISOString(); poser_(c);
  return { ok: true, v: VERSION, session: t, moi: fiche(c) };
}
function fermerTout_(id, sauf) {
  const all = P_().getProperties();
  Object.keys(all).forEach(function (k) { if (k.indexOf('S_') === 0 && k !== sauf && JSON.parse(all[k]).u === id) P_().deleteProperty(k); });
}
function connexion(b) {
  const email = mail_(b.email); essai_(email);
  return verrou_(function () {
  const c = comptes_().filter(function (x) { return x.email === email; })[0];
  if (!c || !memeCle_(c, b.cle)) { essai_(email, true); return { ok: false, error: 'E-mail ou mot de passe incorrect.' }; }
  if (!c.actif) return { ok: false, error: 'Cet accès a été coupé.' };
  essai_(email, false);
  return ouvrir_(c);
  });
}
function parInvit_(t) {
  t = String(t || '');
  const e = /^[0-9a-f]{64}$/.test(t) ? empreinte(t) : '', c = e && comptes_().filter(function (x) { return x.inv === e; })[0];
  if (!c || !c.actif || !(c.invx > Date.now())) throw new Error('Ce lien a déjà servi ou a expiré. Demandez un nouveau lien à Centr Supply.');
  return c;
}
function invitation(b) { const c = parInvit_(b.jeton); return { ok: true, nom: c.nom, email: c.email, role: c.role }; }
function invitationOk(b) {
  return verrou_(function () {
    const c = parInvit_(b.jeton);
    if (!bonneCle_(b.cle)) throw new Error('Mot de passe invalide');
    c.sel = jeton_(); c.h = empreinte(c.sel + b.cle); c.inv = ''; c.invx = 0;
    fermerTout_(c.id); essai_(c.email, false);
    return ouvrir_(c);
  });
}
function deconnexion(b) { if (b.session) P_().deleteProperty('S_' + empreinte(b.session)); return { ok: true }; }
function motDePasse(moi, b) {
  if (moi.cle) throw new Error('Connecte-toi avec ton compte');
  essai_(moi.email);
  return verrou_(function () {
  const c = parId_(moi.id);
  if (!memeCle_(c, b.ancien)) { essai_(moi.email, true); throw new Error('Mot de passe actuel incorrect'); }
  if (!bonneCle_(b.nouveau)) throw new Error('Nouveau mot de passe invalide');
  c.sel = jeton_(); c.h = empreinte(c.sel + b.nouveau); poser_(c);
  fermerTout_(c.id, moi.session); // les autres appareils devront se reconnecter
  return { ok: true };
  });
}
function listeComptes() {
  return comptes_().map(function (c) { return Object.assign(fiche(c), { actif: !!c.actif, pret: !!c.h, invite: c.invx > Date.now(), vu: c.vu || '', cree: c.cree || '' }); })
    .sort(function (a, b) { return a.cree < b.cree ? -1 : 1; });
}
const adminsPrets_ = function (sauf) { return comptes_().filter(function (c) { return c.role === 'admin' && c.actif && c.h && c.id !== sauf; }).length; };
function compteSauver(b) {
  return verrou_(function () {
    const email = mail_(b.email), nom = String(b.nom || '').trim().slice(0, 60), role = String(b.role);
    if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) throw new Error('Adresse e-mail invalide');
    if (!nom) throw new Error('Indique un nom');
    if (!Object.prototype.hasOwnProperty.call(DROITS, role)) throw new Error('Rôle inconnu');
    const cid = role === 'client' ? String(b.client_id || '') : '';
    if (role === 'client' && !ligneClient_(cid)) throw new Error('Choisis un client existant');
    if (comptes_().some(function (x) { return x.email === email && x.id !== b.id; })) throw new Error('Cette adresse a déjà un compte');
    const c = b.id ? parId_(b.id) : { id: Utilities.getUuid().replace(/-/g, '').slice(0, 16), actif: true, h: '', cree: new Date().toISOString() };
    if (c.role === 'admin' && role !== 'admin' && !adminsPrets_(c.id)) throw new Error('Il faut garder au moins un compte admin');
    const change = c.role !== role || c.client_id !== cid || c.email !== email;
    if (c.h && c.email !== email) c.h = ''; // le mot de passe est lié à l'adresse : il faut en choisir un nouveau
    c.email = email; c.nom = nom; c.role = role; c.client_id = cid; poser_(c);
    if (b.id && change) fermerTout_(c.id);
    return { ok: true, id: c.id };
  });
}
/** Lien à usage unique (7 jours) : sert à l'invitation comme au mot de passe oublié. */
function compteLien(id) {
  return verrou_(function () {
    const c = parId_(id), t = jeton_();
    if (!c.actif) throw new Error('Réactive d\'abord ce compte');
    c.inv = empreinte(t); c.invx = Date.now() + INVIT_J * 864e5; poser_(c);
    return { ok: true, jeton: t, email: c.email, nom: c.nom, role: c.role };
  });
}
function compteActif(moi, b) {
  return verrou_(function () {
    const c = parId_(b.id);
    if (!b.actif && c.id === moi.id) throw new Error('Tu ne peux pas couper ton propre compte');
    if (!b.actif && c.role === 'admin' && cleOff() && !adminsPrets_(c.id)) throw new Error('Il faut garder au moins un compte admin');
    c.actif = !!b.actif;
    // coupé : ses sessions restent mais sont refusées (l'app l'apprend et efface l'appareil) ; réactivé : il doit se reconnecter
    if (c.actif) fermerTout_(c.id); else { c.inv = ''; c.invx = 0; }
    poser_(c);
    return { ok: true };
  });
}
function cleCouper(moi) {
  if (moi.cle) throw new Error('Connecte-toi d\'abord avec ton compte admin');
  P_().setProperty('CLE_OFF', '1');
  return { ok: true };
}
function ligneClient_(cid) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  return cid ? readSheet(ss, ss.getSpreadsheetTimeZone(), 'clients', null).rows.filter(function (x) { return String(x.id) === cid; })[0] : null;
}

/* --- Ce qu'un collaborateur reçoit et peut modifier. Liste blanche : ce qui n'est pas écrit ici ne sort pas. --- */
const PRIVE_COLLAB = ['frais', 'provisions', 'stockage', 'journal'];
const PRIX_COMMANDE = ['montant', 'paiement', 'montant_paye', 'date_paiement', 'cout_port'];
const PARAM_COLLAB = ['sessions', 'ecarts', 'etiquette', 'photo', 'process', 'bins', 'dlc', 'livraison'];
const ECRIT_COLLAB = {
  commandes: ['destinataire', 'lignes', 'ups', 'emb', 'statut', 'date_exp', 'transporteur', 'suivi', 'etiquette', 'photos', 'notes', 'poids_g', 'liv_adresse', 'liv_adresse2', 'liv_cp', 'liv_ville', 'liv_pays', 'liv_tel', 'liv_mode', 'transp_impose'],
  retours: ['commande_id', 'produit_id', 'qte', 'motif', 'etat', 'decision', 'notes'],
  produits: ['emplacement', 'poids_g'],
  livraisons: ['tournee_id', 'ordre', 'statut', 'date_statut', 'motif_echec', 'tentative', 'photo', 'gps', 'notes', 'historique'],
  tournees: ['statut', 'km', 'notes']
};
const AJOUT_COLLAB = ['retours', 'mouvements', 'journal'];
const garder_ = function (o, ks) { const r = {}; ks.forEach(function (k) { if (k in o) r[k] = o[k]; }); return r; };
const sans_ = function (o, ks) { const r = {}; Object.keys(o).forEach(function (k) { if (ks.indexOf(k) < 0) r[k] = o[k]; }); return r; };
const json_ = function (x, d) { try { const v = JSON.parse(x || ''); return v == null ? d : v; } catch (e) { return d; } };
function pourCollab(d) {
  const r = {};
  PRIVE_COLLAB.forEach(function (n) { r[n] = []; });
  r.clients = (d.clients || []).map(function (c) { return garder_(c, ['id', 'nom', 'type', 'emballage', 'consignes', 'actif', 'created', 'updated']); });
  r.produits = (d.produits || []).map(function (p) { const o = sans_(p, ['prix', 'cout']); if (p.client_id === '__emb' && Number(p.prix) > 0) o.prix = 1; return o; }); // 1 = « emballage facturable », pas le vrai prix
  r.commandes = (d.commandes || []).map(function (o) { return sans_(o, PRIX_COMMANDE); });
  r.retours = d.retours || []; r.mouvements = d.mouvements || [];
  r.tournees = (d.tournees || []).map(function (t) { return sans_(t, ['cout']); });
  r.livraisons = (d.livraisons || []).map(function (l) { return sans_(l, ['prix', 'jeton_suivi']); });
  r.parametres = (d.parametres || []).filter(function (x) { return PARAM_COLLAB.indexOf(x.id) >= 0 || String(x.id).indexOf('prelev_') === 0; }).map(function (x) {
    if (x.id === 'sessions') return Object.assign({}, x, { valeur: JSON.stringify(json_(x.valeur, []).map(function (s) { return sans_(s, ['rev', 'revL']); })) });
    if (x.id === 'livraison') return Object.assign({}, x, { valeur: JSON.stringify(garder_(json_(x.valeur, {}), ['cps', 'max', 'jours', 'purge', 'actif'])) });
    return x;
  });
  return r;
}
/**
 * Contrôle une écriture de collaborateur. Renvoie false si elle est refusée, sinon l'opération nettoyée.
 * existe = la ligne déjà dans la Sheet (objet) ou null.
 */
function controleCollab(op, existe, moi) {
  const s = op.sheet, row = op.row || {}, id = String(row.id || '');
  if (op.action !== 'upsert' || !id) return false; // aucune suppression
  if (s === 'journal') return { action: 'upsert', sheet: s, row: Object.assign({}, row, { user: moi.nom }) };
  if (s === 'parametres') {
    if (id === 'sessions' || id === 'ecarts') { // listes partagées : on ajoute ses lignes, on ne touche pas à celles des autres
      const a = json_(existe && existe.valeur, []), vu = {}; a.forEach(function (x) { vu[x.id] = 1; });
      json_(row.valeur, []).forEach(function (x) { if (x && x.id && !vu[x.id]) { const n = sans_(x, ['revL']); if (id === 'sessions') n.rev = null; n.u = moi.nom; a.push(n); } });
      return { action: 'upsert', sheet: s, row: { id: id, valeur: JSON.stringify(a.slice(id === 'sessions' ? -300 : -200)) } };
    }
    if (id.indexOf('prelev_') === 0 || (id.indexOf('fa_rc_') === 0 && !existe)) return { action: 'upsert', sheet: s, row: garder_(row, ['id', 'valeur', 'created']) };
    return false;
  }
  if (!existe) return !op.p && AJOUT_COLLAB.indexOf(s) >= 0 ? op : op.p && ECRIT_COLLAB[s] ? op : false; // op.p sur une ligne absente : signalée dans « missing »
  if (!op.p) return AJOUT_COLLAB.indexOf(s) >= 0 ? null : false; // ajout déjà reçu (renvoi réseau) : rien à faire
  const ok = ECRIT_COLLAB[s]; if (!ok) return false;
  const interdit = Object.keys(row).some(function (k) { return ['id', 'updated', 'created'].indexOf(k) < 0 && PRIX_COMMANDE.indexOf(k) < 0 && ok.indexOf(k) < 0; });
  return interdit ? false : { action: 'upsert', sheet: s, p: 1, row: garder_(row, ['id', 'updated'].concat(ok)) };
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
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const c = readSheet(ss, ss.getSpreadsheetTimeZone(), 'clients', null).rows.filter(function (x) { return String(x.portail) === tok; })[0];
  if (!c) throw new Error('Ce lien a été désactivé ou n\'existe pas.');
  return espace(String(c.id));
}

/** Tout ce qu'un client voit (compte ou lien) : ses données seulement, sans adresse, téléphone, note interne ni coût d'achat. */
function espace(cid) {
  const ss = SpreadsheetApp.getActiveSpreadsheet(), tz = ss.getSpreadsheetTimeZone(), all = {};
  ['clients', 'produits', 'commandes', 'retours', 'mouvements', 'frais', 'provisions', 'stockage', 'parametres'].forEach(function (n) { all[n] = readSheet(ss, tz, n, null).rows; });
  cid = String(cid || '');
  const c = cid && all.clients.filter(function (x) { return String(x.id) === cid; })[0];
  if (!c) throw new Error('Client introuvable');
  const mine = function (x) { return String(x.client_id) === cid; };
  const pick = function (ks) { return function (o) { return garder_(o, ks); }; };
  const commandes = all.commandes.filter(mine);
  const own = all.produits.filter(mine);
  const ids = {}; own.forEach(function (p) { ids[String(p.id)] = 1; });
  const used = {};
  commandes.forEach(function (o) { json_(o.lignes, []).concat(json_(o.emb, [])).forEach(function (l) { used[String(l.p)] = 1; }); });
  const produits = own.map(pick(['id', 'client_id', 'sku', 'nom', 'prix', 'seuil', 'delai', 'couverture', 'fefo', 'actif'])).concat(
    all.produits.filter(function (p) { return !ids[String(p.id)] && used[String(p.id)]; }).map(pick(['id', 'client_id', 'nom', 'sku', 'actif'])));
  return {
    clients: [Object.assign(garder_(c, ['id', 'nom', 'type', 'prix_prep', 'prix_upsell', 'prix_retour', 'prix_palette', 'prix_bac', 'grille', 'emballage', 'consignes']), { actif: true })],
    produits: produits,
    commandes: commandes.map(pick(['id', 'numero', 'date', 'client_id', 'destinataire', 'lignes', 'ups', 'emb', 'statut', 'date_exp', 'transporteur', 'suivi', 'montant', 'paiement', 'montant_paye', 'date_paiement', 'created', 'updated'])),
    retours: all.retours.filter(mine).map(pick(['id', 'dossier', 'date', 'client_id', 'commande_id', 'produit_id', 'qte', 'motif', 'etat', 'decision', 'created'])),
    mouvements: all.mouvements.filter(function (m) { return ids[String(m.produit_id)]; }).map(pick(['id', 'date', 'produit_id', 'type', 'qte', 'lot', 'dlc', 'created'])),
    frais: all.frais.filter(mine).map(function (o) { return sans_(o, ['notes']); }),
    provisions: all.provisions.filter(mine),
    stockage: all.stockage.filter(mine).map(function (o) { return sans_(o, ['note']); }),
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
function bulk(ops, moi) {
  const lock = LockService.getScriptLock();
  lock.waitLock(45000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const now = new Date().toISOString();
    const cache = {}, missing = [], afact = {}; let refus = 0;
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
    const ligne = function (c, id) { const i = c.idx[id]; if (i === undefined || !c.data[i]) return null; const o = {}; c.hdr.forEach(function (h, k) { const v = c.data[i][k]; o[h] = typeof v === 'string' && v[0] === "'" ? v.slice(1) : v; }); return o; };
    ops.forEach(function (op) {
      if (!Object.prototype.hasOwnProperty.call(SCHEMA, op.sheet)) throw new Error('Onglet inconnu : ' + op.sheet);
      const c = ctx(op.sheet);
      if (moi) {
        const av = ligne(c, String((op.row || {}).id));
        op = controleCollab(op, av, moi);
        if (op === null) return;
        if (!op) { refus++; return; }
        // Le collaborateur ne voit pas les prix : on note ce qu'il reste à facturer, l'app d'un admin fait le calcul à sa prochaine synchro
        if (op.sheet === 'commandes' && av && ['lignes', 'ups', 'emb'].some(function (k) { return k in op.row && String(op.row[k]) !== String(av[k]); })) afact['fa_cmd_' + av.id] = { l: json_(av.lignes, []), u: Number(av.ups) || 0, e: json_(av.emb, []), m: Number(av.montant) || 0 };
        if (op.sheet === 'retours' && !av && !op.p) afact['fa_ret_' + (op.row.dossier || op.row.id)] = {};
        if (op.sheet === 'livraisons' && av && op.row.statut === 'livre' && av.statut !== 'livre') afact['fa_liv_' + av.id] = {};
      }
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
        if (j !== undefined && c.data[j] && op.si && String(c.data[j][c.hdr.indexOf('updated')]) !== String(op.si)) return; // modifiée entre-temps : on la garde
        if (j !== undefined && c.data[j]) { c.data[j] = null; c.del = true; delete c.idx[String(op.id)]; }
      }
    });
    Object.keys(afact).forEach(function (id) {
      const c = ctx('parametres'), i = c.idx[id], row = { id: id, valeur: JSON.stringify(afact[id]), created: now, updated: now };
      if (i !== undefined && c.data[i]) { c.data[i][c.hdr.indexOf('updated')] = now; if (i < c.base) c.dirty[i] = true; return; } // on garde le montant de départ
      c.data.push(c.hdr.map(function (h) { return cell(h, row[h]); })); c.idx[id] = c.data.length - 1;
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
    return { n: ops.length, missing: missing, refus: refus };
  } finally {
    lock.releaseLock();
  }
}

/** Ligne relue puis réécrite telle quelle : on garde les textes du type 0612… en texte. */
function reCell(hdr, r) {
  return r.map(function (v, k) { return typeof v === 'string' ? cell(hdr[k], v) : v; });
}
