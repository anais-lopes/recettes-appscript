// ============================================================
//  Pwa.gs : service pour l'appli hors ligne, avec accès par personne.
//  NE PAS mettre dans le dépôt public GitHub Pages.
// ============================================================

const PWA_CLE_JETON = 'JETON_PWA';   // ancien jeton unique (transition)
const PWA_CLE_ACCES = 'ACCES_PWA';   // accès par personne : { empreinte : { nom, role, cree, dernier } }
const PWA_FORMAT_TEXTE = 't1';       // à changer si le découpage des recettes change
const PWA_BUDGET_MS = 40000;         // durée maximale d'un lot de textes
const PWA_LOT_MAX = 25;

// À REMPLIR UNE FOIS : sert à fabriquer les liens d'activation.
const URL_PWA = 'https://anais-lopes.github.io/recettes-pwa/';
const URL_SOURCE = 'https://script.google.com/macros/s/AKfycbzB5pyVJP-tfe4X7EpJu98Wpl6VF47Dp0ENhULwnwU8E63vvcHTqalgl3M3plHOVj_UuQ/exec'; 

// Actions autorisées par rôle.
const ROLES_PWA = {
  lecture: ['liste', 'textes', 'photo', 'images', 'suggerer'],
  ecriture: ['liste', 'textes', 'photo', 'images', 'preparer', 'modifier', 'supprimer', 'suggerer', 'favori']
};

// Qui fait la demande en cours (lu par le journal des modifications).
let ACTEUR_ = '';

// La page de ton appli actuelle n'est servie qu'à toi (voir doGet dans Code.gs).
function estProprietaire_() {
  const visiteur = Session.getActiveUser().getEmail();
  return Boolean(visiteur) && visiteur === Session.getEffectiveUser().getEmail();
}

// ---------- Accès par personne ----------
function pwaHacheJeton_(jeton) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, jeton, Utilities.Charset.UTF_8)
    .map((b) => ('0' + (b & 255).toString(16)).slice(-2)).join('');
}

function pwaLireAcces_() {
  try {
    return JSON.parse(PropertiesService.getScriptProperties().getProperty(PWA_CLE_ACCES) || '{}');
  } catch (e) {
    return {};
  }
}

function pwaEcrireAcces_(acces) {
  PropertiesService.getScriptProperties().setProperty(PWA_CLE_ACCES, JSON.stringify(acces));
}

function pwaAvecVerrou_(action) {
  const verrou = LockService.getScriptLock();
  verrou.waitLock(10000);
  try {
    return action();
  } finally {
    verrou.releaseLock();
  }
}

// Renvoie { cle, nom, role } ou null si le jeton est inconnu ou révoqué.
function pwaIdentifier_(jeton) {
  if (!jeton || typeof jeton !== 'string') return null;
  const empreinte = pwaHacheJeton_(jeton);
  const acces = pwaLireAcces_()[empreinte];
  if (acces && ROLES_PWA[acces.role]) return { cle: empreinte, nom: acces.nom, role: acces.role };
  const ancien = PropertiesService.getScriptProperties().getProperty(PWA_CLE_JETON);
  if (ancien && jeton === ancien) return { cle: null, nom: 'ancien jeton', role: 'ecriture' };
  return null;
}

// Retient la date de dernière utilisation (au plus une écriture par heure et par personne).
function pwaNoterUsage_(acces) {
  if (!acces.cle) return;
  try {
    const verrou = LockService.getScriptLock();
    if (!verrou.tryLock(2000)) return;
    try {
      const tous = pwaLireAcces_();
      const a = tous[acces.cle];
      if (!a || Date.now() - (a.dernier || 0) < 3600000) return;
      a.dernier = Date.now();
      pwaEcrireAcces_(tous);
    } finally {
      verrou.releaseLock();
    }
  } catch (e) {
    console.warn('Usage non noté : ' + e.message);
  }
}

// ---------- À LANCER DEPUIS L'ÉDITEUR : gérer les accès ----------

// Modifie NOM et ROLE, lance, puis lis le lien dans le journal d'exécution.
// Le lien n'est affiché qu'une fois : envoie-le par message privé.
function creerAcces() {
  const NOM = 'Fadoule';
  const ROLE = 'ecriture';   // 'lecture' ou 'ecriture'

  if (!NOM.trim()) throw new Error('Écris un nom.');
  if (!ROLES_PWA[ROLE]) throw new Error('Le rôle doit être « lecture » ou « ecriture ».');
  if (!URL_PWA || !URL_SOURCE) throw new Error('Remplis URL_PWA et URL_SOURCE en haut de Pwa.gs.');
  const jeton = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
  pwaAvecVerrou_(() => {
    const acces = pwaLireAcces_();
    const existe = Object.keys(acces).some((k) => acces[k].nom.toLowerCase() === NOM.trim().toLowerCase());
    if (existe) throw new Error('Un accès porte déjà ce nom. Révoque-le d’abord, ou choisis un autre nom.');
    acces[pwaHacheJeton_(jeton)] = { nom: NOM.trim(), role: ROLE, cree: Date.now(), dernier: 0 };
    pwaEcrireAcces_(acces);
  });
  const lien = URL_PWA.replace(/#.*$/, '') + '#a=' + encodeURIComponent(URL_SOURCE) + '&j=' + jeton;
  Logger.log('Accès « ' + NOM.trim() + ' » (' + ROLE + ') créé.\nLien d’activation à envoyer :\n' + lien);
}

function listerAcces() {
  const acces = pwaLireAcces_();
  const format = (t) => (t ? Utilities.formatDate(new Date(t), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm') : 'jamais');
  const lignes = Object.keys(acces).map((k) =>
    '• ' + acces[k].nom + ' : ' + acces[k].role + ' (créé ' + format(acces[k].cree) + ', dernier usage ' + format(acces[k].dernier) + ')');
  if (PropertiesService.getScriptProperties().getProperty(PWA_CLE_JETON)) {
    lignes.push('• ANCIEN JETON UNIQUE encore actif (écriture) : lance revoquerAncienJeton quand tous les appareils sont passés au nouveau système.');
  }
  Logger.log(lignes.length ? lignes.join('\n') : 'Aucun accès.');
}

function revoquerAcces() {
  const NOM = 'Anais';
  pwaAvecVerrou_(() => {
    const acces = pwaLireAcces_();
    const cles = Object.keys(acces).filter((k) => acces[k].nom.toLowerCase() === NOM.trim().toLowerCase());
    if (!cles.length) throw new Error('Aucun accès à ce nom. Lance listerAcces.');
    cles.forEach((k) => delete acces[k]);
    pwaEcrireAcces_(acces);
  });
  Logger.log('Accès « ' + NOM + ' » révoqué : son jeton est refusé dès la prochaine requête.');
}

function changerRoleAcces() {
  const NOM = 'Maman';
  const ROLE = 'lecture';   // 'lecture' ou 'ecriture'
  if (!ROLES_PWA[ROLE]) throw new Error('Le rôle doit être « lecture » ou « ecriture ».');
  pwaAvecVerrou_(() => {
    const acces = pwaLireAcces_();
    const cles = Object.keys(acces).filter((k) => acces[k].nom.toLowerCase() === NOM.trim().toLowerCase());
    if (!cles.length) throw new Error('Aucun accès à ce nom. Lance listerAcces.');
    cles.forEach((k) => { acces[k].role = ROLE; });
    pwaEcrireAcces_(acces);
  });
  Logger.log('Accès « ' + NOM + ' » : rôle ' + ROLE + '.');
}

// À lancer une fois que ton propre appareil utilise un nouvel accès.
function revoquerAncienJeton() {
  PropertiesService.getScriptProperties().deleteProperty(PWA_CLE_JETON);
  Logger.log('Ancien jeton unique supprimé.');
}

// ---------- Réception des demandes ----------
function doPost(e) {
  try {
    // Sécurité : sans la protection de doGet, un déploiement public exposerait toute ton appli.
    if (String(doGet).indexOf('estProprietaire_') === -1) {
      throw new Error('Service désactivé : protège d’abord la fonction doGet dans Code.gs.');
    }
    const demande = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const acces = pwaIdentifier_(demande.jeton);
    if (!acces)       return pwaReponse_({ ok: false, code: 'droit', erreur: 'Accès « ' + acces.nom + ' » (rôle ' + acces.role + ') : action « ' + demande.action + ' » non autorisée.' });

    const actions = {
      liste: () => pwaListe_(),
      textes: () => pwaTextes_(demande.ids),
      photo: () => pwaPhoto_(demande.id),
      images: () => pwaImages_(),
      preparer: () => preparerModification(pwaId_(demande.id)),
      modifier: () => modifierRecette(pwaDonneesModif_(demande.donnees)),
      supprimer: () => { supprimerRecette(pwaId_(demande.id)); return {}; },
      ajouter: () => enregistrerRecette(pwaDonneesAjout_(demande.donnees)),
      importer: () => importerRecette(String(demande.url || '')),
      lirephoto: () => importerDepuisPhoto(String(demande.src || '')),
      favori: () => ({ avertissement: definirFavori(pwaId_(demande.id), demande.valeur === true) }),
      suggerer: () => pwaSuggestion_(demande.message, acces)
    };
    if (!Object.prototype.hasOwnProperty.call(actions, demande.action)) {
      throw new Error('Demande inconnue : « ' + demande.action + ' » (connues : ' + Object.keys(actions).join(', ') + ')');
    }
    if (ROLES_PWA[acces.role].indexOf(demande.action) === -1) {
      return pwaReponse_({ ok: false, code: 'droit', erreur: 'Ton accès est en lecture seule.' });
    }

    ACTEUR_ = acces.nom;
    const resultat = actions[demande.action]();
    if (['modifier', 'supprimer', 'ajouter'].indexOf(demande.action) !== -1) {
      CacheService.getScriptCache().remove('PWA_N'); // la liste des noms est à refaire
    }
    pwaNoterUsage_(acces);
    return pwaReponse_({ ok: true, donnees: resultat });
  } catch (erreur) {
    console.warn(erreur.stack || erreur.message);
    return pwaReponse_({ ok: false, code: 'erreur', erreur: erreur.message });
  }
}

function pwaReponse_(objet) {
  return ContentService.createTextOutput(JSON.stringify(objet)).setMimeType(ContentService.MimeType.JSON);
}

function pwaId_(id) {
  if (typeof id !== 'string' || !id) throw new Error('Recette invalide.');
  return id;
}

// On ne transmet que les champs attendus, avec le bon type.
function pwaDonneesModif_(d) {
  d = d || {};
  return {
    id: pwaId_(d.id),
    titre: String(d.titre || ''),
    rubriques: Array.isArray(d.rubriques) ? d.rubriques.filter((r) => typeof r === 'string') : [],
    texte: String(d.texte || ''),
    note: String(d.note || ''),
    empreinte: String(d.empreinte || '')
  };
}

function pwaDonneesAjout_(d) {
  d = d || {};
  const texte = (v) => String(v || '');
  const p = d.photo;
  return {
    titre: texte(d.titre),
    rubriques: Array.isArray(d.rubriques) ? d.rubriques.filter((r) => typeof r === 'string') : [],
    personnes: texte(d.personnes),
    temps: texte(d.temps),
    ingredients: texte(d.ingredients),
    preparation: texte(d.preparation),
    note: texte(d.note),
    source: texte(d.source),
    photo: p && typeof p.src === 'string' ? { src: p.src, largeur: Number(p.largeur), hauteur: Number(p.hauteur) } : null
  };
}
// ---------- Liste ----------
function pwaListe_() {
  const donnees = listerRecettes();
  const proprietes = PropertiesService.getUserProperties().getProperties();
  const ajouts = donnees.recettes.some((r) => !r.ajout) ? pwaDatesAjout_() : {};
  const recettes = donnees.recettes.map((r) => ({
    id: r.id,
    nom: r.nom,
    rubriques: r.rubriques,
    favori: r.favori,
    modif: r.modif,
    ajout: r.ajout || ajouts[r.id] || '',
    vTexte: [PWA_FORMAT_TEXTE, r.modif, pwaHache_(proprietes['NOTE_' + r.id] || '')].join('|'),
    vPhoto: r.version
  }));
  pwaMemoriser_(recettes);
  return {
    rubriques: donnees.rubriques,
    recettes: recettes,
    etat: donnees.etat,
    smiley: donnees.smiley,
    vImages: pwaVersionImages_()
  };
}

function pwaDatesAjout_() {
  const ids = Object.keys(lireDossiers_().parId);
  const dates = {};
  for (let i = 0; i < ids.length; i += 40) {
    const q = '(' + ids.slice(i, i + 40).map((id) => "'" + id + "' in parents").join(' or ') + ') and trashed = false';
    let page = null;
    do {
      const params = { q: q, fields: 'nextPageToken, files(id, createdTime, shortcutDetails)', pageSize: 1000 };
      if (page) params.pageToken = page;
      const reponse = Drive.Files.list(params);
      (reponse.files || []).forEach((f) => {
        const cible = f.shortcutDetails ? f.shortcutDetails.targetId : '';
        if (!cible) dates[f.id] = f.createdTime;
        else if (!dates[cible]) dates[cible] = f.createdTime;
      });
      page = reponse.nextPageToken;
    } while (page);
  }
  return dates;
}

function pwaHache_(texte) {
  if (!texte) return '';
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, texte, Utilities.Charset.UTF_8));
}

// ---------- Contrôle : seuls les fichiers de la liste des recettes peuvent être lus ----------
function pwaMemoriser_(recettes) {
  const texte = JSON.stringify(recettes.map((r) => [r.id, r.nom]));
  const cases = {};
  let n = 0;
  for (let i = 0; i < texte.length; i += 30000) cases['PWA_' + n++] = texte.slice(i, i + 30000);
  cases.PWA_N = String(n);
  try {
    CacheService.getScriptCache().putAll(cases, 21600);
  } catch (e) {
    console.warn('Liste non mémorisée : ' + e.message);
  }
}

function pwaNoms_() {
  const cache = CacheService.getScriptCache();
  const n = Number(cache.get('PWA_N') || 0);
  if (n) {
    const cles = Array.from({ length: n }, (x, i) => 'PWA_' + i);
    const cases = cache.getAll(cles);
    if (cles.every((c) => cases[c])) return new Map(JSON.parse(cles.map((c) => cases[c]).join('')));
  }
  return new Map(pwaListe_().recettes.map((r) => [r.id, r.nom]));
}

// ---------- Textes, par lots ----------
function pwaTextes_(ids) {
  const debut = Date.now();
  const noms = pwaNoms_();
  const proprietes = PropertiesService.getUserProperties().getProperties();
  const journal = lireDonnees_(FICHIER_JOURNAL) || {};
  const recettes = {};
  const erreurs = {};
  for (const id of (Array.isArray(ids) ? ids : []).slice(0, PWA_LOT_MAX)) {
    if (Date.now() - debut > PWA_BUDGET_MS) break;
    if (!noms.has(id)) { erreurs[id] = 'Recette introuvable.'; continue; }
    try {
      const fichier = DriveApp.getFileById(id);
      const lu = texteRecette_(fichier);
      const recette = decouperRecette(lu.texte, noms.get(id));
      Object.assign(recette, dates_(fichier, lu.creation));
      recette.note = proprietes['NOTE_' + id] || '';
      recette.journal = journal[id] || [];
      recettes[id] = recette;
    } catch (e) {
      erreurs[id] = e.message;
    }
  }
  return { recettes: recettes, erreurs: erreurs };
}

// ---------- Photo ----------
function pwaPhoto_(id) {
  if (!pwaNoms_().has(id)) throw new Error('Recette introuvable.');
  return { src: lirePhoto(id) };
}

// ---------- Logo et icônes de rubriques ----------
function pwaImages_() {
  return typeof lireImagesAppli === 'function' ? lireImagesAppli() : {};
}

function pwaVersionImages_() {
  const id = PropertiesService.getScriptProperties().getProperty('DOSSIER_IMAGES');
  if (!id) return '';
  const traces = [];
  const fichiers = DriveApp.getFolderById(id).getFiles();
  while (fichiers.hasNext()) {
    const f = fichiers.next();
    traces.push(f.getName() + f.getLastUpdated().getTime());
  }
  return pwaHache_(traces.sort().join('|'));
}

function testerPwa() {
  const liste = pwaListe_();
  Logger.log(liste.recettes.length + ' recettes, ' + liste.rubriques.length + ' rubriques');
  const lot = pwaTextes_(liste.recettes.slice(0, 3).map((r) => r.id));
  Logger.log(Object.keys(lot.recettes).length + ' textes lus, ' + Object.keys(lot.erreurs).length + ' erreur(s)');
}

// ---------- Suggestions envoyées par e-mail ----------
const PWA_SUGGESTION_MAX = 2000;   // caractères
const PWA_SUGGESTION_PAUSE = 300;  // secondes entre deux envois d'une même personne

function pwaSuggestion_(texte, acces) {
  const message = String(texte || '').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').trim();
  if (!message) throw new Error('Écris d’abord ton message.');
  if (message.length > PWA_SUGGESTION_MAX) throw new Error('Message trop long (' + PWA_SUGGESTION_MAX + ' caractères au maximum).');
  const destinataire = PropertiesService.getScriptProperties().getProperty('SUGGESTIONS_EMAIL');
  if (!destinataire) throw new Error('La réception des suggestions n’est pas configurée.');

  // Un envoi toutes les 5 minutes par personne.
  const cache = CacheService.getScriptCache();
  const cle = 'SUGG_' + (acces.cle || 'ancien');
  if (cache.get(cle)) throw new Error('Un message vient d’être envoyé. Réessaie dans quelques minutes.');

  const date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'dd/MM/yyyy HH:mm');
  MailApp.sendEmail({
    to: destinataire,
    subject: '[Mes recettes] Suggestion de ' + String(acces.nom).replace(/[\r\n]+/g, ' '),
    body: message + '\n\n—\nEnvoyé par ' + acces.nom + ' le ' + date,
    name: 'Mes recettes'
  });
  cache.put(cle, '1', PWA_SUGGESTION_PAUSE);
  return {};
}

// À LANCER UNE FOIS depuis l'éditeur : écris l'adresse qui doit recevoir les suggestions.
// Un e-mail de test est envoyé, ce qui déclenche aussi la demande d'autorisation.
function definirAdresseSuggestions() {
  const ADRESSE = '326anais@gmail.com';
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(ADRESSE)) throw new Error('Adresse invalide.');
  PropertiesService.getScriptProperties().setProperty('SUGGESTIONS_EMAIL', ADRESSE);
  MailApp.sendEmail({
    to: ADRESSE,
    subject: '[Mes recettes] Test de réception',
    body: 'Si tu lis ce message, les suggestions arriveront bien ici.'
  });
  Logger.log('Adresse enregistrée : ' + ADRESSE);
}

