// Fonction appelée par Google quand on ouvre l'adresse de l'application.
// function doGet() {
//   return HtmlService.createTemplateFromFile('Index')
//     .evaluate() // assemble la page
//     .setTitle('Mes recettes')
//     // Adapte la page à la largeur de l'écran (iPad, téléphone).
//     .addMetaTag('viewport', 'width=device-width, initial-scale=1');
// }
//retiré pour mettre en place la pwa


function doGet() {
  if (!estProprietaire_()) return ContentService.createTextOutput('Accès réservé.');
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('Mes recettes')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

// Insère le contenu d'un autre fichier HTML dans Index.html.
function include(nom) {
  return HtmlService.createHtmlOutputFromFile(nom).getContent();
}

const TYPE_GOOGLE_DOC = 'application/vnd.google-apps.document';
const TYPE_DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const TYPES_RECETTE = [
  TYPE_DOCX,              // .docx
  'application/msword',   // .doc
  TYPE_GOOGLE_DOC         // Google Doc
];

const AUTRE = 'Autre';
const TYPE_RACCOURCI = 'application/vnd.google-apps.shortcut';
const REGLE_PHOTO = 'r2';

// Les dossiers commençant par un « z » minuscule sont exclus, sauf celui-ci.
const DOSSIER_Z_INCLUS = 'zz gato';

// { parId : { idDossier : rubrique }, parNom : { rubrique : [idDossier, …] } }
function lireDossiers_() {
  const idRacine = PropertiesService.getScriptProperties().getProperty('DOSSIER_ID');
  if (!idRacine) throw new Error('La propriété de script DOSSIER_ID est absente.');
  const parId = {};
  const parNom = {};
  const ajouter = (dossier, rubrique) => {
    // « A Tester » ou « à tester » devient la rubrique « À tester », sous-dossiers compris.
    const aTester = rubrique.normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().toLowerCase() === 'a tester';
    if (aTester) rubrique = 'À tester';
    parId[dossier.getId()] = rubrique;
    if (!parNom[rubrique]) parNom[rubrique] = [];
    parNom[rubrique].push(dossier.getId());
    if (aTester) {
      const sousDossiers = dossier.getFolders();
      while (sousDossiers.hasNext()) ajouter(sousDossiers.next(), rubrique);
    }
  };
  // Le dossier et tous ses sous-dossiers forment une seule rubrique.
  const ajouterTout = (dossier, rubrique) => {
    ajouter(dossier, rubrique);
    const enfants = dossier.getFolders();
    while (enfants.hasNext()) ajouterTout(enfants.next(), rubrique);
  };
  const dossiers = DriveApp.getFolderById(idRacine).getFolders();
  while (dossiers.hasNext()) {
    const dossier = dossiers.next();
    const nom = dossier.getName();
    if (nom.trim().toLowerCase() === DOSSIER_Z_INCLUS) ajouterTout(dossier, nom);
    else if (!/^z/.test(nom)) ajouter(dossier, nom);
  }
  return { parId: parId, parNom: parNom };
}


// Tous les fichiers et raccourcis rangés dans ces dossiers (40 dossiers par requête).
function elementsDesDossiers_(ids) {
  const elements = [];
  for (let i = 0; i < ids.length; i += 40) {
    const q = '(' + ids.slice(i, i + 40).map((id) => "'" + id + "' in parents").join(' or ') + ') and trashed = false';
    let page = null;
    do {
      const params = {
        q: q,
        fields: 'nextPageToken, files(id, name, mimeType, createdTime, modifiedTime, parents, shortcutDetails)',
        pageSize: 1000
      };
      if (page) params.pageToken = page;
      const reponse = Drive.Files.list(params);
      elements.push(...(reponse.files || []));
      page = reponse.nextPageToken;
    } while (page);
  }
  return elements;
}

// Liste les recettes (noms seulement, sans ouvrir les fichiers).
function listerRecettes() {
  const idDossier = PropertiesService.getScriptProperties().getProperty('DOSSIER_ID');
  if (!idDossier) throw new Error('La propriété de script DOSSIER_ID est absente.');

  // 1. Les sous-dossiers = les rubriques (et « Autre » pour les dossiers en « z »).
  const dossiers = lireDossiers_();
  const rubriqueParId = dossiers.parId;
  const rubriques = Object.keys(dossiers.parNom)
    // « Autre » est toujours placée en dernier.
    .sort((a, b) => (a === AUTRE) - (b === AUTRE) || a.localeCompare(b, 'fr'));

  const recettes = {};
  // Change quand la règle de choix des photos change : la page redemande alors les photos.
  const regle = REGLE_PHOTO + '-' + (PropertiesService.getScriptProperties().getProperty('SMILEYS_DATE') || '');

  // 2. Les fichiers de tous ces dossiers.
  elementsDesDossiers_(Object.keys(rubriqueParId)).forEach((f) => {
    const raccourci = f.mimeType === TYPE_RACCOURCI;
    const type = raccourci ? f.shortcutDetails.targetMimeType : f.mimeType;
    const id = raccourci ? f.shortcutDetails.targetId : f.id;
    if (!TYPES_RECETTE.includes(type)) return; // PDF, images… ignorés

    if (!recettes[id]) {
      // « version » : si le fichier change, la page redemande sa photo.
      recettes[id] = { id: id, nom: f.name.replace(/\.docx?$/i, ''), type: type, version: (f.modifiedTime || '') + '|' + regle, rubriques: [], favori: false };
    }
    // La date du vrai fichier compte plus que celle d'un raccourci.
    if (!raccourci || !recettes[id].modif) recettes[id].modif = f.modifiedTime || '';
    if (!raccourci || !recettes[id].ajout) recettes[id].ajout = f.createdTime || '';
    (f.parents || []).forEach((p) => {
      const rubrique = rubriqueParId[p];
      if (rubrique && !recettes[id].rubriques.includes(rubrique)) recettes[id].rubriques.push(rubrique);
    });
  });

  const favori = calculFavoris_();
  Object.values(recettes).forEach((r) => { r.favori = favori(r.id); });

  return { rubriques: rubriques, recettes: Object.values(recettes), etat: lireEtat_(), smiley: lireSmileyFavori_() };
}

// Pour tester depuis l'éditeur.
function tester() {
  const donnees = listerRecettes();
  Logger.log(donnees.rubriques.length + ' rubriques, ' + donnees.recettes.length + ' recettes');
  Logger.log(JSON.stringify(donnees.recettes.slice(0, 3), null, 1));
}

// ---------- Mémoire de l'application (favoris, rubriques épinglées, historique) ----------
// Stockée dans les propriétés de TON compte Google : rien dans le dépôt, rien dans Drive.

// Les fonctions finissant par « _ » ne sont pas appelables depuis la page.
function lireEtat_() {
  const proprietes = PropertiesService.getUserProperties();
  const lire = (cle) => {
    try {
      const valeur = JSON.parse(proprietes.getProperty(cle));
      return Array.isArray(valeur) ? valeur : null;
    } catch (e) {
      return null;
    }
  };
  // epinglees = null : jamais enregistré, la page garde ses rubriques par défaut.
  return { epinglees: lire('EPINGLEES'), historique: lire('HISTORIQUE') || [] };
}

// Appelée par la page à chaque changement (le dernier état envoyé remplace le précédent).
function sauverEtat(etat) {
  const liste = (valeur, max) =>
    (Array.isArray(valeur) ? valeur : []).filter((x) => typeof x === 'string').slice(0, max);
  PropertiesService.getUserProperties().setProperties({
    EPINGLEES: JSON.stringify(liste(etat.epinglees, 4)),
    HISTORIQUE: JSON.stringify(liste(etat.historique, 30))
  });
}

// ---------- Lecture d'une recette ----------

// Convertit au besoin le fichier en Google Doc temporaire, applique « action » à son identifiant,
// puis met la copie à la corbeille. L'original n'est jamais modifié.
function avecCopieGoogle_(fichier, action) {
  if (fichier.getMimeType() === TYPE_GOOGLE_DOC) return action(fichier.getId());
  const copie = Drive.Files.create(
    { name: 'temp-lecture-recette', mimeType: TYPE_GOOGLE_DOC }, // le type demandé déclenche la conversion
    fichier.getBlob()
  );
  try {
    return action(copie.id);
  } finally {
    DriveApp.getFileById(copie.id).setTrashed(true);
  }
}

// DocumentApp échoue parfois sur un document tout juste converti : on réessaie.
function ouvrirDocument_(id) {
  for (let essai = 1; ; essai++) {
    try {
      return DocumentApp.openById(id).getBody();
    } catch (e) {
      if (essai === 3) throw e;
      Utilities.sleep(essai * 1500);
    }
  }
}

function avecGoogleDoc_(fichier, action) {
  return avecCopieGoogle_(fichier, (id) => action(ouvrirDocument_(id)));
}

// Secours sans DocumentApp : Drive fournit directement le texte du Google Doc.
function exporterTexte_(id) {
  const reponse = UrlFetchApp.fetch(
    'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(id) + '/export?mimeType=text%2Fplain',
    { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true }
  );
  if (reponse.getResponseCode() !== 200) throw new Error('Export du texte refusé (code ' + reponse.getResponseCode() + ').');
  return reponse.getContentText('UTF-8').replace(/^\uFEFF/, '');
}

// Texte d'un .docx, lu directement dans son XML : aucune conversion, aucune copie dans Drive.
function texteDuXml_(xml) {
  let texte = '';
  const utile = xml.replace(/<mc:Fallback\b[\s\S]*?<\/mc:Fallback>/g, ''); // évite les zones de texte en double
  const motif = /<w:t(?:\s[^>]*)?>([^<]*)<\/w:t>|<w:tab\/>|<w:(?:br|cr)\b[^>]*\/>|<\/w:p>|<w:p(?=[ >])/g;
  let m;
  while ((m = motif.exec(utile))) {
    if (m[1] !== undefined) texte += decoderXml_(m[1]);
    else if (m[0] === '<w:tab/>') texte += '\t';
    else texte += '\n'; // les lignes vides sont retirées ensuite
  }
  return texte;
}

// Renvoie { texte, methode }. Essaie les méthodes de la plus simple à la dernière chance.
function texteRecette_(fichier) {
  const erreurs = [];
  if (fichier.getMimeType() === TYPE_DOCX) {
    try {
      const ouvert = ouvrirDocx_(fichier);
      return { texte: texteDuXml_(ouvert.doc), methode: 'lecture directe', creation: creationWord_(ouvert.parties) };
    } catch (e) {
      // Par exemple un ancien .doc renommé en .docx : on passe par la conversion.
      erreurs.push('lecture directe : ' + e.message);
    }
  }
  try {
    return avecCopieGoogle_(fichier, (id) => {
      try {
        return { texte: ouvrirDocument_(id).getText(), methode: 'DocumentApp' };
      } catch (e) {
        erreurs.push('DocumentApp : ' + e.message);
        return { texte: exporterTexte_(id), methode: 'export texte' };
      }
    });
  } catch (e) {
    erreurs.push(e.message);
    throw new Error('Lecture impossible (' + erreurs.join(' | ') + ')');
  }
}

// Date de création enregistrée par Word dans le fichier, si elle existe.
function creationWord_(parties) {
  const infos = parties.find((p) => p.getName() === 'docProps/core.xml');
  const m = infos && infos.getDataAsString('UTF-8').match(/<dcterms:created[^>]*>([^<]+)</);
  return m && !isNaN(Date.parse(m[1])) ? new Date(m[1]).toISOString() : '';
}

// Sans date dans le fichier, on donne la date d'arrivée dans Drive (création ou import).
function dates_(fichier, creationWord) {
  return {
    creee: creationWord || fichier.getDateCreated().toISOString(),
    origineCreation: creationWord ? 'word' : 'drive',
    modifiee: fichier.getLastUpdated().toISOString()
  };
}

// Appelée par la page à l'ouverture d'une recette.
function lireRecette(id, nom) {
  const fichier = DriveApp.getFileById(id);
  const lu = texteRecette_(fichier);
  const recette = decouperRecette(lu.texte, nom);
  Object.assign(recette, dates_(fichier, lu.creation));
  recette.note = lireNote_(id);
  recette.journal = lireJournal_(id);
  recette.id = id;
  recette.nom = nom;
  return recette;
}

// À lancer depuis l'éditeur : écris une partie du nom d'une recette qui pose problème.
function diagnosticLecture() {
  const NOM_CHERCHE = '';
  listerRecettes().recettes
    .filter((r) => r.nom.toLowerCase().includes(NOM_CHERCHE.toLowerCase()))
    .slice(0, 8)
    .forEach((r) => {
      try {
        const fichier = DriveApp.getFileById(r.id);
        const infos = r.nom + ' (' + fichier.getMimeType() + ', ' + Math.round(fichier.getSize() / 1024) + ' Ko)';
        const lu = texteRecette_(fichier);
        Logger.log(infos + ' : OK par ' + lu.methode + ', ' + lu.texte.trim().length + ' caractères');
      } catch (e) {
        Logger.log(r.nom + ' : ERREUR ' + e.message);
      }
    });
}

// ---------- Photo d'une recette ----------

// Formats que le navigateur sait afficher.
const TYPES_PHOTO = { jpg: 'image/jpeg', jpeg: 'image/jpeg', png: 'image/png', gif: 'image/gif', webp: 'image/webp' };
// En dessous de cette taille, une image est considérée comme un smiley ou une icône.
const TAILLE_MIN_PHOTO = 15 * 1024; // en octets

// Si la détection automatique manque un smiley, colle ici son empreinte (voir diagnosticPhotos).
const SMILEYS_MANUELS = [];
// Une même image présente dans au moins ce nombre de fichiers est un smiley, pas un plat.
const SEUIL_SMILEY = 3;

// Appelée par la page. Renvoie la photo sous forme de texte (« data:image/… »), ou '' s'il n'y en a pas.
function lirePhoto(id) {
  const photo = choisirPhoto_(listerImages_(DriveApp.getFileById(id)));
  return photo ? 'data:' + photo.type + ';base64,' + Utilities.base64Encode(photo.octets) : '';
}

// Empreinte d'une image : deux images identiques ont la même.
function empreinte_(octets) {
  return Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, octets));
}

function smileys_() {
  const trouves = JSON.parse(PropertiesService.getScriptProperties().getProperty('SMILEYS') || '[]');
  return trouves.concat(SMILEYS_MANUELS);
}

// À LANCER UNE FOIS depuis l'éditeur. Parcourt des fichiers .docx (pendant 4 min 30 au plus)
// et retient les images qui reviennent dans plusieurs recettes. Ne modifie aucun fichier.
function trouverSmileys() {
  const debut = Date.now();
  const recettes = listerRecettes().recettes;
  recettes.sort(() => Math.random() - 0.5); // échantillon varié si tout ne peut pas être lu
  const compte = {};
  let lus = 0;
  for (const r of recettes) {
    if (Date.now() - debut > 270000) break;
    try {
      const fichier = DriveApp.getFileById(r.id);
      if (fichier.getMimeType() !== TYPE_DOCX) continue;
      const vues = new Set(imagesDuDocx_(fichier)
        .filter((i) => i.octets.length >= TAILLE_MIN_PHOTO)
        .map((i) => empreinte_(i.octets)));
      vues.forEach((e) => {
        if (!compte[e]) compte[e] = [];
        compte[e].push(r.nom);
      });
      lus++;
    } catch (e) {
      Logger.log(r.nom + ' : ignorée (' + e.message + ')');
    }
  }
  // Les smileys déjà trouvés lors d'un lancement précédent sont conservés.
  const proprietes = PropertiesService.getScriptProperties();
  const liste = new Set(JSON.parse(proprietes.getProperty('SMILEYS') || '[]'));
  Object.keys(compte).filter((e) => compte[e].length >= SEUIL_SMILEY).forEach((e) => {
    liste.add(e);
    Logger.log('Smiley probable ' + e + ' : ' + compte[e].length + ' fichiers, ex. ' + compte[e].slice(0, 5).join(' / '));
  });
  proprietes.setProperties({ SMILEYS: JSON.stringify([...liste]), SMILEYS_DATE: String(Date.now()) });
  Logger.log(lus + ' fichiers lus, ' + liste.size + ' image(s) considérée(s) comme smiley.');
}

// Appelée par la page : « cette image n'est pas une photo du plat ».
// L'image est retenue comme smiley pour toutes les recettes. Aucun fichier n'est modifié.
function marquerSmiley(id) {
  const photo = choisirPhoto_(listerImages_(DriveApp.getFileById(id)));
  if (!photo) return '';
  const proprietes = PropertiesService.getScriptProperties();
  const liste = new Set(JSON.parse(proprietes.getProperty('SMILEYS') || '[]'));
  liste.add(empreinte_(photo.octets));
  const date = String(Date.now());
  proprietes.setProperties({ SMILEYS: JSON.stringify([...liste]), SMILEYS_DATE: date });
  return date;
}

// Efface la détection, par exemple si une vraie photo a été prise pour un smiley.
function oublierSmileys() {
  const proprietes = PropertiesService.getScriptProperties();
  proprietes.deleteProperty('SMILEYS');
  proprietes.setProperty('SMILEYS_DATE', String(Date.now()));
}

// Toutes les images contenues dans un fichier : [{ nom, type, octets }]
function listerImages_(fichier) {
  if (fichier.getMimeType() === TYPE_DOCX) {
    try {
      return imagesDuDocx_(fichier);
    } catch (e) {
      // Fichier impossible à décompresser : on passe par la conversion ci-dessous.
      console.warn('Décompression impossible (' + fichier.getName() + ') : ' + e.message);
    }
  }
  return imagesDuGoogleDoc_(fichier);
}

// Un .docx est une archive zip : ses images sont rangées dans le dossier « word/media ».
// C'est rapide, rien n'est créé dans Drive, et les images « flottantes » sont trouvées aussi.
function imagesDuDocx_(fichier) {
  const archive = fichier.getBlob().setContentType('application/zip');
  const parties = Utilities.unzip(archive);
  const petites = petitesImages_(parties);
  return parties
    .filter((element) => /^word\/media\//i.test(element.getName()))
    .map((element) => {
      const nom = element.getName().split('/').pop();
      const extension = nom.split('.').pop().toLowerCase();
      return { nom: nom, type: TYPES_PHOTO[extension] || extension, octets: element.getBytes(), petite: petites.has(nom) };
    });
}

// Une image affichée en tout petit dans le document est un smiley, même si son fichier est lourd.
const COTE_SMILEY = 1260000; // 3,5 cm (360000 = 1 cm)

// Noms des images dont tous les affichages mesurés sont petits.
function petitesImages_(parties) {
  const texte = (nom) => {
    const partie = parties.find((p) => p.getName() === nom);
    return partie ? partie.getDataAsString('UTF-8') : '';
  };
  const cibles = {}; // identifiant du lien -> nom de l'image
  (texte('word/_rels/document.xml.rels').match(/<Relationship\b[^>]*>/g) || []).forEach((lien) => {
    const id = (lien.match(/Id="([^"]*)"/) || [])[1];
    const cible = (lien.match(/Target="([^"]*)"/) || [])[1] || '';
    if (/media\//.test(cible)) cibles[id] = cible.split('/').pop();
  });
  const grandes = new Set();
  const petites = new Set();
  const dessins = texte('word/document.xml').match(/<wp:(inline|anchor)\b[\s\S]*?<\/wp:\1>/g) || [];
  dessins.forEach((dessin) => {
    const taille = dessin.match(/<wp:extent cx="(\d+)" cy="(\d+)"/);
    const liens = [...dessin.matchAll(/r:embed="([^"]*)"/g)];
    if (!taille || liens.length !== 1 || !cibles[liens[0][1]]) return;
    const petite = Number(taille[1]) <= COTE_SMILEY && Number(taille[2]) <= COTE_SMILEY;
    (petite ? petites : grandes).add(cibles[liens[0][1]]);
  });
  grandes.forEach((nom) => petites.delete(nom));
  return petites;
}

// Pour les anciens .doc et les Google Docs : images dans le texte + images flottantes.
function imagesDuGoogleDoc_(fichier) {
  return avecGoogleDoc_(fichier, (corps) => {
    const images = corps.getImages();
    corps.getParagraphs().forEach((p) => images.push(...p.getPositionedImages()));
    return images.map((image, i) => {
      const blob = image.getBlob();
      return { nom: 'image ' + (i + 1), type: blob.getContentType(), octets: blob.getBytes() };
    });
  });
}

// La photo du plat = la plus lourde des images affichables (hors petites images).
function choisirPhoto_(images) {
  // Une photo ajoutée par l'appli est toujours prioritaire.
  const ajoutee = images.find((i) => i.nom.indexOf('photo-appli') === 0);
  if (ajoutee) return ajoutee;
  const affichables = Object.values(TYPES_PHOTO);
  const smileys = new Set(smileys_());
  return images
    .filter((i) => affichables.includes(i.type) && !i.petite && i.octets.length >= TAILLE_MIN_PHOTO && !smileys.has(empreinte_(i.octets)))
    .sort((a, b) => b.octets.length - a.octets.length)[0] || null;
}

// À lancer depuis l'éditeur : montre les images trouvées et celle qui est retenue.
// Pour viser une recette précise, écris une partie de son nom entre les guillemets.
function diagnosticPhotos() {
  const NOM_CHERCHE = '';
  listerRecettes().recettes
    .filter((r) => r.nom.toLowerCase().includes(NOM_CHERCHE.toLowerCase()))
    .slice(0, 8)
    .forEach((r) => {
      try {
        const images = listerImages_(DriveApp.getFileById(r.id));
        const retenue = choisirPhoto_(images);
        const detail = images.map((i) =>
          '  ' + (i === retenue ? '=> ' : '   ') + i.nom + ' (' + i.type + ', ' + Math.round(i.octets.length / 1024) + ' Ko) empreinte ' + empreinte_(i.octets));
        Logger.log(r.nom + ' : ' + images.length + ' image(s)\n' + detail.join('\n'));
      } catch (e) {
        Logger.log(r.nom + ' : ERREUR ' + e.message);
      }
    });
}

// Sépare le texte en ingrédients / étapes. Ne touche pas à Drive : testable seul.
function decouperRecette(texte, nom) {
  const recette = { personnes: '', temps: '', ingredients: [], etapes: [] };
  const avant = [];
  const lignes = texte.replace(/\u00a0/g, ' ')
    .split(/[\r\n\u000b\u2028]+/)
    .map((l) => l.trim())
    .filter(Boolean);

  // Un titre de section : « Ingrédients : … », « Préparation : », « Réalisation », « Étapes »…
  // Il peut être suivi de texte sur la même ligne (« Ingrédients : Il vous faut pour 10… »).
  const entete = /^(ingr[eé]dients?|pr[eé]paration|r[eé]alisation|[eé]tapes?|recette|m[eé]thode)\b\s*(?:\([^)]*\))?\s*([:：])?\s*(.*)$/i;
  // Une phrase d'action au milieu des ingrédients (« Préchauffer le four à 200°. ») devient une étape.
  const instruction = /^\p{Lu}\p{L}*er\s.+\.$/u;

  let partie = null;   // 'ingredients' ou 'etapes'
  let trouve = false;  // au moins un titre de section reconnu

  lignes.forEach((ligne, i) => {
    if (i === 0 && nom && ligne.toLowerCase() === nom.toLowerCase()) return; // le titre du document

    const m = ligne.match(entete);
    // Sans « : », on n'accepte que les lignes courtes, pour ne pas confondre avec une phrase.
    if (m && (m[2] || ligne.length <= 40)) {
      trouve = true;
      partie = /^ingr/i.test(m[1]) ? 'ingredients' : 'etapes';
      const reste = m[3].trim();
      if (partie === 'ingredients' && reste) {
        recette.personnes = reste.replace(/^il (vous )?faut\s*/i, '').replace(/^./, (c) => c.toUpperCase());
      } else if (reste) {
        recette.etapes.push(reste);
      }
      return;
    }

    if (!partie) {
      if (/^pour /i.test(ligne)) recette.personnes = ligne;
      else if (/^(temps|dur[eé]e)/i.test(ligne)) recette.temps = ligne.replace(/^\S+\s*:?\s*/, '');
      else if (!trouve) avant.push(ligne);
      return;
    }

    const propre = ligne.replace(/^(\d+[.)]|[-•*–])\s+/, ''); // retire « 1. » ou « - »
    if (partie === 'ingredients' && instruction.test(propre)) recette.etapes.push(propre);
    else recette[partie].push(propre);
  });

  // Aucun titre reconnu : tout va dans les étapes, pour ne rien perdre.
  if (!trouve) recette.etapes = avant;
  return recette;
}

// Pour tester le découpage sur un texte, sans Drive.
function testerDecoupage() {
  const texte = 'Flans de carottes\nIngrédients : Il vous faut pour 10 coulants\n500 gr de carottes\n1 œuf\nPréchauffer le four à 200°.\nPréparation :\nÉplucher les carottes.\nMixer.';
  Logger.log(JSON.stringify(decouperRecette(texte, 'Flans de carottes'), null, 1));
}

// Compte ce qu'il y a dans chaque sous-dossier (types de fichiers, sous-dossiers).
function diagnostic() {
  const idDossier = PropertiesService.getScriptProperties().getProperty('DOSSIER_ID');
  const types = {};
  const exemples = {};
  const lignes = [];

  const sousDossiers = DriveApp.getFolderById(idDossier).getFolders();
  while (sousDossiers.hasNext()) {
    const dossier = sousDossiers.next();
    let nbFichiers = 0;
    let nbDossiers = 0;

    const fichiers = dossier.getFiles();
    while (fichiers.hasNext()) {
      const fichier = fichiers.next();
      const type = fichier.getMimeType();
      nbFichiers++;
      types[type] = (types[type] || 0) + 1;
      if (!exemples[type]) exemples[type] = dossier.getName() + ' / ' + fichier.getName();
    }
    const dessous = dossier.getFolders();
    while (dessous.hasNext()) { dessous.next(); nbDossiers++; }

    lignes.push(dossier.getName() + ' : ' + nbFichiers + ' fichiers, ' + nbDossiers + ' sous-dossiers');
  }
  Logger.log(lignes.join('\n'));
  Logger.log(JSON.stringify({ types: types, exemples: exemples }, null, 1));
}