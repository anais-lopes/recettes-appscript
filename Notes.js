// ---------- Notes personnelles et favoris ----------
// Tout est gardé dans les propriétés de ton compte Google : les fichiers Word ne sont pas modifiés.

const NOTE_MAX = 2000; // caractères par note

function lireNote_(id) {
  return PropertiesService.getUserProperties().getProperty('NOTE_' + id) || '';
}

// Appelée par la page. Une note vide est effacée.
function enregistrerNote(id, texte) {
  const note = String(texte || '').trim();
  if (note.length > NOTE_MAX) throw new Error('Note trop longue (' + NOTE_MAX + ' caractères au maximum).');
  verifierRecette_(lireDossiers_(), id);
  const proprietes = PropertiesService.getUserProperties();
  if (note) proprietes.setProperty('NOTE_' + id, note);
  else proprietes.deleteProperty('NOTE_' + id);
  return note;
}

// Une propriété est limitée en taille : les longues listes sont découpées en morceaux.
function lireGros_(cle) {
  const tout = PropertiesService.getUserProperties().getProperties();
  let texte = '';
  for (let i = 0; i < Number(tout[cle + '_N'] || 0); i++) texte += tout[cle + '_' + i] || '';
  return texte ? JSON.parse(texte) : null;
}

function ecrireGros_(cle, valeur) {
  const texte = JSON.stringify(valeur);
  const morceaux = {};
  let n = 0;
  for (let i = 0; i < texte.length; i += 8000) morceaux[cle + '_' + n++] = texte.slice(i, i + 8000);
  morceaux[cle + '_N'] = String(n);
  PropertiesService.getUserProperties().setProperties(morceaux);
}

// Tes choix avec le bouton Favori : { id : true / false }.
// Les favoris enregistrés par l'ancienne version sont repris.
function choixFavoris_() {
  const garde = lireDonnees_(FICHIER_FAVORIS);
  if (garde) return garde;
  // Première utilisation de cette version : reprise des choix gardés dans les propriétés du compte.
  let choix = lireGros_('FAVORIS_CHOIX');
  if (!choix) {
    const anciens = JSON.parse(PropertiesService.getUserProperties().getProperty('FAVORIS') || '[]');
    choix = Object.fromEntries(anciens.map((id) => [id, true]));
  }
  ecrireDonnees_(FICHIER_FAVORIS, choix);
  return choix;
}

// Ton choix dans l'appli l'emporte ; sinon, la présence du smiley dans le fichier décide.
function calculFavoris_() {
  const choix = choixFavoris_();
  const analyse = lireAnalyse_(reglesSmiley_());
  return (id) => (choix.hasOwnProperty(id) ? choix[id] : Boolean(analyse[id] && analyse[id][1] === 1));
}

function definirFavori(id, valeur) {
  return avecVerrou_(() => {
    verifierRecette_(lireDossiers_(), id);
    const favori = Boolean(valeur);
    const choix = choixFavoris_();
    choix[id] = favori;
    ecrireDonnees_(FICHIER_FAVORIS, choix); // dans Drive : aucune limite de nombre
    // Le smiley est ajouté (ou retiré) dans le fichier Word. Un échec ici ne doit pas annuler le favori.
    try {
      return synchroniserSmileyWord_(id, favori);
    } catch (e) {
      return 'Favori enregistré, mais le fichier Word n’a pas pu être modifié : ' + e.message;
    }
  });
}

// ---------- Repérer le smiley des favoris dans les fichiers ----------

// Les empreintes du smiley favori (et de ses éventuelles autres versions).
function reglesSmiley_() {
  const proprietes = PropertiesService.getScriptProperties();
  const id = proprietes.getProperty('SMILEY_FAVORI_ID');
  let principale = proprietes.getProperty('SMILEY_FAVORI_EMPREINTE');
  if (!principale && id) { // smiley choisi avec la version précédente
    principale = empreinte_(DriveApp.getFileById(id).getBlob().getBytes());
    proprietes.setProperty('SMILEY_FAVORI_EMPREINTE', principale);
  }
  const variantes = JSON.parse(proprietes.getProperty('SMILEY_VARIANTES') || '[]');
  return principale ? [...new Set([principale, ...variantes])].sort() : [];
}

// Résultat des fichiers déjà analysés : { id : [date du fichier, 1 smiley | 0 sans | 2 erreur] }.
// Il est oublié si le smiley choisi change.
function lireAnalyse_(regles) {
  const garde = lireDonnees_(FICHIER_ANALYSE);
  return garde && garde.regle === regles.join() ? garde.fichiers : {};
}

function contientSmiley_(fichier, regles) {
  return listerImages_(fichier).some((image) => regles.includes(empreinte_(image.octets)));
}

// Appelée en boucle par la page : analyse pendant 40 secondes les fichiers nouveaux ou modifiés.
function analyserFavoris() {
  const debut = Date.now();
  const regles = reglesSmiley_();
  if (!regles.length) return { sansSmiley: true, favoris: {}, restantes: 0, erreurs: 0 };

  const recettes = listerRecettes().recettes;
  const connus = lireAnalyse_(regles);
  const aFaire = recettes.filter((r) => !connus[r.id] || connus[r.id][0] !== r.modif);
  const nouveaux = {};
  for (const r of aFaire) {
    if (Date.now() - debut > 40000) break;
    try {
      nouveaux[r.id] = [r.modif, contientSmiley_(DriveApp.getFileById(r.id), regles) ? 1 : 0];
    } catch (e) {
      console.warn(r.nom + ' : ' + e.message);
      nouveaux[r.id] = [r.modif, 2];
    }
  }

  const fichiers = avecVerrou_(() => {
    // On relit avant d'écrire, au cas où un autre appareil analyse en même temps.
    const tous = Object.assign(lireAnalyse_(regles), nouveaux);
    ecrireDonnees_(FICHIER_ANALYSE, { regle: regles.join(), fichiers: tous });
    return tous;
  });
  const favori = calculFavoris_();
  return {
    favoris: Object.fromEntries(recettes.map((r) => [r.id, favori(r.id)])),
    restantes: recettes.filter((r) => !fichiers[r.id] || fichiers[r.id][0] !== r.modif).length,
    erreurs: recettes.filter((r) => fichiers[r.id] && fichiers[r.id][1] === 2).length
  };
}

// Si certains fichiers avec smiley ne sont pas reconnus, ils contiennent peut-être une autre
// version de l'image. Mets ici les numéros des candidats qui sont aussi ton smiley.
function ajouterVersionsSmiley() {
  const NUMEROS = [2];
  const proprietes = PropertiesService.getScriptProperties();
  const liste = JSON.parse(proprietes.getProperty('SMILEY_CANDIDATS') || '[]');
  const variantes = NUMEROS.map((n) => {
    if (!liste[n - 1]) throw new Error('Pas de candidat ' + n + '.');
    return liste[n - 1].empreinte;
  });
  const exclues = new Set(JSON.parse(proprietes.getProperty('SMILEYS') || '[]').concat(variantes));
  proprietes.setProperties({
    SMILEY_VARIANTES: JSON.stringify(variantes),
    SMILEYS: JSON.stringify([...exclues]),
    SMILEYS_DATE: String(Date.now())
  });
  Logger.log(variantes.length + ' autre(s) version(s) enregistrée(s). Recharge l’application.');
}

// Pour vérifier une recette précise depuis l'éditeur.
function diagnosticFavori() {
  const NOM_CHERCHE = '';
  const regles = reglesSmiley_();
  if (!regles.length) return Logger.log('Aucun smiley choisi : lance d’abord trouverSmileyFavori.');
  listerRecettes().recettes
    .filter((r) => r.nom.toLowerCase().includes(NOM_CHERCHE.toLowerCase()))
    .slice(0, 8)
    .forEach((r) => {
      try {
        Logger.log(r.nom + ' : smiley ' + (contientSmiley_(DriveApp.getFileById(r.id), regles) ? 'trouvé' : 'non trouvé') +
          ', favorite dans l’appli : ' + (r.favori ? 'oui' : 'non'));
      } catch (e) {
        Logger.log(r.nom + ' : ERREUR ' + e.message);
      }
    });
}