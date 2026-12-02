// ---------- Données de l'application dans Drive, et journal des modifications ----------
// Les favoris, l'analyse des smileys et le journal sont gardés dans de petits fichiers texte
// du dossier « Mes recettes - sauvegardes » : plus de limite de taille, contrairement aux
// propriétés du compte Google (500 Ko au total). Ne supprime pas ces fichiers.

const FICHIER_FAVORIS = 'recettes-favoris.json';
const FICHIER_ANALYSE = 'recettes-analyse-smiley.json';
const FICHIER_JOURNAL = 'recettes-journal.json';
const JOURNAL_MAX_PAR_RECETTE = 30; // modifications gardées par recette
const JOURNAL_MAX_CHANGEMENTS = 30; // lignes détaillées par modification

function fichierDonnees_(nom, creer) {
  const proprietes = PropertiesService.getScriptProperties();
  const cle = 'DONNEES_' + nom;
  const id = proprietes.getProperty(cle);
  if (id) {
    try {
      const existant = DriveApp.getFileById(id);
      if (!existant.isTrashed()) return existant;
    } catch (e) {
      // Fichier disparu : on le cherche ou on le recrée.
    }
  }
  const dossier = dossierSauvegardes_();
  const trouves = dossier.getFilesByName(nom);
  let fichier = trouves.hasNext() ? trouves.next() : null;
  if (!fichier && creer) fichier = dossier.createFile(nom, '{}', 'application/json');
  if (fichier) proprietes.setProperty(cle, fichier.getId());
  return fichier;
}

// Renvoie l'objet enregistré, ou null s'il n'y a rien (ou si le fichier est illisible).
function lireDonnees_(nom) {
  const fichier = fichierDonnees_(nom, false);
  if (!fichier) return null;
  try {
    return JSON.parse(fichier.getBlob().getDataAsString('UTF-8'));
  } catch (e) {
    console.warn(nom + ' illisible : ' + e.message);
    return null;
  }
}

function ecrireDonnees_(nom, valeur) {
  fichierDonnees_(nom, true).setContent(JSON.stringify(valeur));
}

// ---------- Journal des modifications ----------
// Une modification = { d : date ISO, c : [ [genre, titre, avant, après], … ] }
// genre : 'm' modifié (avant → après), 's' supprimé, 'a' ajouté, 'i' simple information.

function coupe_(texte) {
  const t = String(texte || '');
  return t.length > 140 ? t.slice(0, 139) + '…' : t;
}

// Compare deux listes de lignes : [{ a : ancienne, b : nouvelle }] (a ou b vide si ajout / suppression).
function differences_(avant, apres) {
  const reperes = lignesCommunes_(avant, apres).concat([[avant.length, apres.length]]);
  const diffs = [];
  let i = 0;
  let j = 0;
  reperes.forEach(([finI, finJ]) => {
    while (i < finI && j < finJ) diffs.push({ a: avant[i++], b: apres[j++] });
    while (i < finI) diffs.push({ a: avant[i++], b: '' });
    while (j < finJ) diffs.push({ a: '', b: apres[j++] });
    i = finI + 1;
    j = finJ + 1;
  });
  return diffs;
}

function changementsTexte_(avant, apres) {
  return differences_(avant, apres).map((d) =>
    d.a && d.b ? ['m', '', coupe_(d.a), coupe_(d.b)]
      : d.a ? ['s', '', coupe_(d.a), '']
        : ['a', '', '', coupe_(d.b)]);
}

function changementsRubriques_(avant, apres) {
  const a = [...avant].sort().join(', ');
  const b = [...apres].sort().join(', ');
  return a === b ? [] : [['m', 'Rubriques', a, b]];
}

// À appeler pendant qu'on détient le verrou. Une erreur ici ne doit jamais bloquer une modification.
function noterModification_(id, changements) {
  if (!changements.length) return;
  if (typeof ACTEUR_ !== 'undefined' && ACTEUR_) changements = changements.concat([['i', '', 'par ' + ACTEUR_, '']]);
  try {
    const journal = lireDonnees_(FICHIER_JOURNAL) || {};
    const liste = changements.slice(0, JOURNAL_MAX_CHANGEMENTS);
    if (changements.length > JOURNAL_MAX_CHANGEMENTS) {
      liste.push(['i', '', '… et ' + (changements.length - JOURNAL_MAX_CHANGEMENTS) + ' autre(s) changement(s)', '']);
    }
    journal[id] = [{ d: new Date().toISOString(), c: liste }].concat(journal[id] || []).slice(0, JOURNAL_MAX_PAR_RECETTE);
    ecrireDonnees_(FICHIER_JOURNAL, journal);
  } catch (e) {
    console.warn('Journal non écrit : ' + e.message);
  }
}

function lireJournal_(id) {
  const journal = lireDonnees_(FICHIER_JOURNAL);
  return (journal && journal[id]) || [];
}