# Centr Supply Ops — contexte pour Claude Code

Outil interne de Centr Supply (logistique e-commerce / 3PL à Caen) : clients, commandes, préparation (scan QR des bacs), stock (FEFO/DLC), retours, paiements, provisions, stockage palettes, grilles tarifaires, rapports.
Interface et textes **en français**. Utilisateur non développeur : expliquer simplement ce qui change.

## Fichiers
| Fichier | Rôle | Où il vit |
|---|---|---|
| `index.html` | Toute l'application (HTML + CSS + JS vanilla, ~330 ko, un seul `<script>`) | GitHub `lemarg14/CentrSupply-Saas` → Vercel |
| `sw.js` | Service worker (cache PWA). **Incrémenter `centr-ops-vNN` à chaque livraison** | GitHub |
| `manifest.webmanifest`, `icon.svg`, `icon-192.png`, `icon-512.png` | PWA | GitHub |
| `Code.gs` | Back-end Google Apps Script : la Google Sheet sert de base de données | Collé dans Apps Script, déployé en « Application Web » (toute modif = Déployer → Gérer les déploiements → Nouvelle version) |

Pas de build, pas de dépendances npm. Librairies chargées à la demande depuis jsDelivr : `qrcode-generator@1.4.4` (étiquettes QR), `jsqr@1.4.0` (lecture caméra si pas de BarcodeDetector).

## Données
- `SCHEMA` (identique dans `index.html` et `Code.gs` — **les garder synchronisés**) : `clients, produits, commandes, retours, mouvements, frais, stockage, provisions, parametres, journal`. Un onglet de Sheet par table, ligne 1 = en-têtes, colonne A = `id`.
- `Code.gs` : `doPost` actions `ping`, `all` (lecture), `since` (lecture incrémentale ; `updated` est posé par le serveur), `bulk` (upsert/delete par lots), `photo` (photo de colis → Google Drive), `portal` (lien client en lecture seule, filtré). Jeton dans les propriétés du script (`TOKEN`). `ensureSheet` crée onglets/colonnes manquants automatiquement.
- Côté app : `DB` en mémoire + `localStorage` (`cs_db`, cache écrit en différé), file d'envoi `Q` (`cs_queue`, écrite immédiatement et en priorité), `flush()` par lots de 200.
- Synchro (v22) : `put()` n'envoie que les champs modifiés (`p:1` = partiel) ; si la ligne n'existe plus dans la Sheet, `Code.gs` la renvoie dans `missing` et l'app renvoie la ligne complète. `pull()` utilise `since` (lignes modifiées depuis `cs_since` + liste des id) et une relecture complète (`all`) toutes les 6 h ou via « Synchroniser ». La fusion (`mergeFull`/`mergeSince`) garde toujours la version locale des lignes en attente dans `Q` ou modifiées (`TOUCH`) pendant le téléchargement. Pas de synchro auto pendant le scan, une photo ou une modale (`busyUI`).
- Photos : jamais supprimées d'IndexedDB avant envoi réussi ; `PDB` a un délai max de 4 s (bug Safari PWA : IndexedDB qui ne répond pas) et bascule alors sur `PH_MEM` (mémoire, envoi direct) ; compteur `PHQ` affiché dans l'indicateur de synchro, erreurs Drive en bandeau. Config URL + clé dans `cs_cfg` (jamais dans le code). Sans URL = mode démo/local (`demoDB()`).
- Champs JSON stockés en texte dans la Sheet : `commandes.lignes` `[{p,q,u}]`, `commandes.emb` `[{p,q}]`, `commandes.photos`, `clients.consignes`, `clients.grille`, `parametres.valeur`. Sérialisation dans `serRow()`, lecture/normalisation dans `normRow()` / `normDB()`.
- Préfixe `'` ajouté par `Code.gs` aux textes commençant par = + - @ ou un chiffre (sauf `RAW_FIELDS` dates).

## Calculs clés (fonctions)
- Stock : `stockOf(pid)` = mouvements + retours remis en stock − lignes de commandes (hors annulées) − consommables (`consoUse`). FEFO : `lotsOf`, `pickLots`.
- Montant d'une commande : `orderFee(c, lignes, ups, emb)` — grille client (`prepFee`, paliers par nb d'articles) sinon prix simple `prices(c).prep` ; + emballages facturés (`embTot`) ; + prix des produits vendus du stock propre. `recalcPlan` / `applyRecalc` / `dataCheck` / `checkForm` = vérification et recalcul.
- Lignes automatiques sur la note (table `frais`, champ `auto`) recalculées par `stkAuto()` (appelé au chargement, après `pull`, après changements de stockage / commandes) : stockage `stk_<client>_<AAAA-MM>` (prorata jour : `stkPeriods`, `stkBillData`), remise volume `rem_…`, forfaits mensuels `ff_…` (`grilleRows`). Autres `auto` : `retour`, `reception`, `presta`.
- Reste dû : `due()`, `dueItems()`, `dueTotal()` (les remises négatives viennent en déduction). Note du mois : `releveData`, `releveText`.
- Import CSV Shopify / TikTok Shop : `readImport` (détection TikTok, dates MM/JJ, lignes description, lots), `matchHow`/`matchProd`/`matchK` (SKU, SKU de base, famille, nom multilingue via `fuzzyName`), `guessK` (lots « 3 bags »), associations mémorisées dans `localStorage` `cs_map`.
- Mode scan (`scanStart`, `onScan`, `scanDraw`, `camStart`, objet `SC`) : cueillette par bac (QR `CS:BIN:<BAC>`, `binKey`), confirmation de quantité, mode douchette (clavier, `fixLayout` AZERTY), emballage avec consignes cochables, photo de colis (`PH`, `phOpen`, `stampPhoto`, `photoSync` via IndexedDB `PDB`).
- Vues : `VIEWS` (today = écran « Préparer » mobile, home, orders, picking, payments, returns, stock, forecast, clients, client, reports, process, labels, settings, portal…), rendu par `render()` → `vXxx()` qui renvoie `{title, html}`. Actions UI : objet `ACT` (attribut `data-act`), délégation de clic globale.

## Conventions
- Code dense en une ligne par fonction : modifier par remplacements ciblés, ne pas reformater tout le fichier.
- Design v22 (bloc `<style>` « NOUVEAU DESIGN » après le CSS d'origine) : Inter, noir & blanc, thème clair par défaut. Mobile = préparation (`vToday`, nav basse Préparer/Commandes/Retours/Stock/Plus) ; ordinateur = gestion (barre latérale groupée `NAV_G`, bloc « À faire » en tête de l'accueil). Tableaux en cartes sur mobile (`labelCells`).
- App iPhone (v24, 2e bloc `<style>` « APP iPHONE ») : barre d'état `default` (texte noir), rebond coupé + tirer pour synchroniser (`#ptr`), fenêtres en panneaux qui montent du bas (glisser vers le bas = fermer), filtres en pastilles défilantes (`mobEnhance` regroupe les `select` des `.toolbar` dans `.tb-row`), « + » de l'en-tête contextuel (`quickAdd`), commandes affichées par 60 sur mobile (`ORD_LIM`), raccourcis d'icône du manifest (`?go=today|returns|stock`). Rendu après synchro en douceur (`softRender`, attend la fin d'une saisie).
- Tester dans un navigateur (Playwright/Chromium) en mode démo : ouvrir `index.html`, `localStorage.clear()`, recharger.
- Après une modif de `SCHEMA` : mettre à jour **les deux** fichiers et prévenir qu'il faut redéployer `Code.gs` (sinon erreur de synchro « Onglet inconnu »).
