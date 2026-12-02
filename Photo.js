// ---------- Ajouter une recette à partir d'une photo ----------
// Google Drive sait lire le texte d'une image : quand on lui demande de la
// transformer en Google Doc, il y écrit le texte qu'il reconnaît (« OCR »).

// Appelée par la page. src : « data:image/jpeg;base64,… »
// Aucune recette n'est enregistrée ici : le résultat est à relire dans le formulaire.
function importerDepuisPhoto(src) {
  const m = String(src).match(/^data:image\/jpeg;base64,(.+)$/);
  if (!m) throw new Error('Photo invalide.');
  const octets = Utilities.base64Decode(m[1]);
  // Google conseille 2 Mo au maximum pour la lecture du texte.
  if (octets.length > 2 * 1024 * 1024) throw new Error('Photo trop lourde. Essaie de photographier seulement la recette.');

  const texte = lireTextePhoto_(Utilities.newBlob(octets, 'image/jpeg', 'photo-recette.jpg'));
  if (!texte.trim()) throw new Error('Aucun texte reconnu. Reprends la photo bien à plat, nette et bien éclairée.');
  return analyserTextePhoto_(texte);
}

function lireTextePhoto_(image) {
  // Document temporaire, mis à la corbeille juste après la lecture.
  const copie = Drive.Files.create(
    { name: 'temp-lecture-photo', mimeType: TYPE_GOOGLE_DOC },
    image,
    { ocrLanguage: 'fr' }
  );
  try {
    try {
      return ouvrirDocument_(copie.id).getText();
    } catch (e) {
      return exporterTexte_(copie.id); // même secours que pour les recettes
    }
  } finally {
    DriveApp.getFileById(copie.id).setTrashed(true);
  }
}

// Ne touche pas à Drive : testable seul.
function analyserTextePhoto_(texte) {
  const lignes = texte.replace(/ /g, ' ')
    .split(/[\r\n\u000b\u2028]+/)
    .map((l) => l.trim())
    // Retire les lignes sans lettre ni chiffre (traits, taches, soulignements).
    .filter((l) => /[\p{L}\p{N}]/u.test(l));

  // La première ligne est prise comme titre si elle ressemble à un titre.
  let titre = '';
  const pasUnTitre = /^(ingr[eé]dients?|pr[eé]paration|r[eé]alisation|pour |temps|dur[eé]e|\d)/i;
  if (lignes.length && lignes[0].length <= 80 && !pasUnTitre.test(lignes[0])) titre = lignes.shift();

  // Même découpage que pour tes fichiers Word.
  const recette = decouperRecette(lignes.join('\n'), '');
  const sectionsTrouvees = recette.ingredients.length > 0 && recette.etapes.length > 0;
  return {
    titre: titre,
    personnes: recette.personnes,
    temps: recette.temps,
    ingredients: recette.ingredients,
    etapes: recollerPhrases_(recette.etapes),
    complet: sectionsTrouvees
  };
}

// Sur une photo, une phrase est souvent coupée en fin de ligne : on la recolle
// quand la ligne n'a pas de ponctuation finale et que la suite commence par une minuscule.
function recollerPhrases_(lignes) {
  return lignes.reduce((resultat, ligne) => {
    const avant = resultat[resultat.length - 1];
    if (avant && !/[.!?:;]$/.test(avant) && /^\p{Ll}/u.test(ligne)) resultat[resultat.length - 1] = avant + ' ' + ligne;
    else resultat.push(ligne);
    return resultat;
  }, []);
}
