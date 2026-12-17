// ---------- Modifier, reclasser et supprimer une recette ----------

const DOSSIER_SAUVEGARDES = 'Mes recettes - sauvegardes';

function nomPropre_(titre) {
  return String(titre || '').replace(/[\u0000-\u001f\\/]+/g, '-').trim().replace(/\.docx?$/i, '').slice(0, 150);
}

function avecVerrou_(action) {
  const verrou = LockService.getUserLock();
  verrou.waitLock(20000); // une seule modification à la fois
  try {
    return action();
  } finally {
    verrou.releaseLock();
  }
}

// Relance une opération Google si l'erreur est passagère (500, 502, 503, 504…).
function avecReessais_(action, essais) {
  essais = essais || 4;
  for (let i = 1; ; i++) {
    try {
      return action();
    } catch (e) {
      const passagere = /\b(500|502|503|504)\b|Server Error|Backend Error|rate limit/i.test(String(e.message));
      if (!passagere || i >= essais) throw e;
      Utilities.sleep(i * 1500);
    }
  }
}

// Le fichier d'une recette et ses raccourcis, rangés dans les dossiers de l'application.
function elementsDeRecette_(dossiers, id) {
  return elementsDesDossiers_(Object.keys(dossiers.parId)).filter((f) =>
    f.id === id || (f.mimeType === TYPE_RACCOURCI && f.shortcutDetails.targetId === id));
}

// Empêche d'ouvrir ou de modifier un fichier qui n'est pas une recette de l'application.
function verifierRecette_(dossiers, id) {
  const elements = elementsDeRecette_(dossiers, id);
  if (!elements.length) throw new Error('Recette introuvable. Recharge la page.');
  return elements;
}

// Vrai si une AUTRE recette porte déjà ce nom dans une de ces rubriques.
function nomPris_(dossiers, rubriques, nom, idIgnore) {
  const ids = [].concat(...rubriques.map((r) => dossiers.parNom[r]));
  const cherche = nom.toLowerCase();
  return elementsDesDossiers_(ids).some((f) => {
    const cible = f.mimeType === TYPE_RACCOURCI ? f.shortcutDetails.targetId : f.id;
    return cible !== idIgnore && f.name.replace(/\.docx?$/i, '').toLowerCase() === cherche;
  });
}

// Dossier dans lequel ranger un élément d'une rubrique.
function dossierCible_(dossiers, rubrique) {
  const ids = dossiers.parNom[rubrique];
  if (rubrique !== AUTRE) return ids[0];
  // Pour « Autre » : zDivers s'il existe, sinon un dossier « zAutre » créé au besoin.
  const racine = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('DOSSIER_ID'));
  for (const nom of ['zDivers', 'zAutre']) {
    const trouves = racine.getFoldersByName(nom);
    if (trouves.hasNext()) return trouves.next().getId();
  }
  const cree = racine.createFolder('zAutre');
  dossiers.parId[cree.getId()] = AUTRE;
  ids.push(cree.getId());
  return cree.getId();
}

function creerRaccourci_(nom, idDossier, idCible) {
  Drive.Files.create({ name: nom, mimeType: TYPE_RACCOURCI, parents: [idDossier], shortcutDetails: { targetId: idCible } });
}

// ---------- Rubriques ----------
// Une recette = un vrai fichier + un raccourci dans chacune de ses autres rubriques.

function changerRubriques(id, rubriques) {
  return avecVerrou_(() => {
    const dossiers = lireDossiers_();
    const avant = rubriquesDeRecette_(dossiers, verifierRecette_(dossiers, id));
    const voulues = appliquerRubriques_(dossiers, id, validerRubriques_(dossiers, rubriques));
    noterModification_(id, changementsRubriques_(avant, voulues));
    return voulues;
  });
}

// Les rubriques où se trouve une recette (fichier ou raccourcis).
function rubriquesDeRecette_(dossiers, elements) {
  return [...new Set([].concat(...elements.map((f) => (f.parents || []).map((p) => dossiers.parId[p]).filter(Boolean))))];
}

function validerRubriques_(dossiers, rubriques) {
  const valides = [...new Set(rubriques || [])].filter((r) => dossiers.parNom.hasOwnProperty(r));
  if (!valides.length) throw new Error('Choisis au moins une rubrique.');
  return valides;
}

function appliquerRubriques_(dossiers, id, voulues) {
  const elements = verifierRecette_(dossiers, id);
  const rubriquesDe = (f) => (f.parents || []).map((p) => dossiers.parId[p]).filter(Boolean);
  const original = elements.find((f) => f.id === id);
  let raccourcis = elements.filter((f) => f.id !== id);
  const nomFichier = (original || raccourcis[0]).name;
  const presentes = new Set([].concat(...elements.map(rubriquesDe)));
  if (voulues.some((r) => !presentes.has(r)) && nomPris_(dossiers, voulues.filter((r) => !presentes.has(r)), nomFichier.replace(/\.docx?$/i, ''), id)) {
    throw new Error('Une autre recette porte déjà ce nom dans une des rubriques choisies.');
  }

  // 1. Si la rubrique du vrai fichier est retirée, on le déplace (il n'est jamais supprimé ici).
  let places = new Set();
  if (original) {
    const actuelles = rubriquesDe(original);
    if (actuelles.some((r) => !voulues.includes(r))) {
      const gardee = actuelles.find((r) => voulues.includes(r));
      const retirer = original.parents.filter((p) => dossiers.parId[p] && !voulues.includes(dossiers.parId[p]));
      const options = { removeParents: retirer.join(',') };
      if (!gardee) options.addParents = dossierCible_(dossiers, voulues[0]);
      Drive.Files.update({}, id, null, options);
      places = new Set([gardee || voulues[0]]);
      actuelles.filter((r) => voulues.includes(r)).forEach((r) => places.add(r));
    } else {
      places = new Set(actuelles);
    }
  }

  // 2. On crée les raccourcis manquants…
  const avecRaccourci = new Set([].concat(...raccourcis.map(rubriquesDe)));
  voulues.filter((r) => !places.has(r) && !avecRaccourci.has(r))
    .forEach((r) => creerRaccourci_(nomFichier, dossierCible_(dossiers, r), id));

  // 3. … puis on retire les raccourcis devenus inutiles.
  raccourcis.forEach((f) => {
    const r = rubriquesDe(f)[0];
    if (!voulues.includes(r) || places.has(r)) DriveApp.getFileById(f.id).setTrashed(true);
  });
  return voulues;
}

// ---------- Renommer une rubrique (= renommer son dossier Drive) ----------
function renommerRubrique(ancien, nouveau) {
  return avecVerrou_(() => {
    ancien = String(ancien || '');
    nouveau = String(nouveau || '').replace(/[\u0000-\u001f\\/]+/g, '-').trim().slice(0, 100);
    if (!nouveau) throw new Error('Le nom est obligatoire.');
    if (/^z/.test(nouveau)) throw new Error('Le nom ne peut pas commencer par « z » (ces dossiers sont masqués).');
    const sansAccent = (t) => t.normalize('NFD').replace(/[\u0300-\u036f]/g, '').trim().toLowerCase();
    if (sansAccent(nouveau) === 'a tester') throw new Error('Ce nom est réservé.');

    const dossiers = lireDossiers_();
    if (!dossiers.parNom.hasOwnProperty(ancien)) throw new Error('Rubrique introuvable. Recharge la page.');
    if (ancien === AUTRE || sansAccent(ancien) === 'a tester' || sansAccent(ancien) === DOSSIER_Z_INCLUS) {
      throw new Error('Cette rubrique ne peut pas être renommée.');
    }
    if (nouveau === ancien) return { rubrique: ancien };
    if (Object.keys(dossiers.parNom).some((r) => r.toLowerCase() === nouveau.toLowerCase())) {
      throw new Error('Une rubrique porte déjà ce nom.');
    }

    // Seuls les dossiers placés directement sous le dossier principal sont renommés.
    const racine = DriveApp.getFolderById(PropertiesService.getScriptProperties().getProperty('DOSSIER_ID'));
    const enfants = racine.getFolders();
    let renommes = 0;
    while (enfants.hasNext()) {
      const d = enfants.next();
      if (d.getName() === ancien && dossiers.parNom[ancien].includes(d.getId())) {
        d.setName(nouveau);
        renommes++;
      }
    }
    if (!renommes) throw new Error('Dossier introuvable dans Drive.');
    CacheService.getScriptCache().remove('PWA_N');
    return { rubrique: nouveau };
  });
}

// ---------- Suppression ----------
// Rien n'est effacé définitivement : tout part dans la corbeille de Drive.

function supprimerRecette(id) {
  avecVerrou_(() => {
    const elements = verifierRecette_(lireDossiers_(), id);
    // Le fichier d'abord : si Google refuse, rien d'autre n'est touché.
    DriveApp.getFileById(id).setTrashed(true);
    elements.filter((f) => f.id !== id).forEach((f) => DriveApp.getFileById(f.id).setTrashed(true));
    // La note est conservée : elle revient si tu restaures la recette depuis la corbeille.
  });
}

// ---------- Sauvegarde avant modification ----------
// Le dossier est placé à la racine de ton Drive, en dehors du dossier des recettes.

function dossierSauvegardes_() {
  const proprietes = PropertiesService.getScriptProperties();
  const id = proprietes.getProperty('SAUVEGARDES_ID');
  if (id) {
    try {
      const existant = DriveApp.getFolderById(id);
      if (!existant.isTrashed()) return existant;
    } catch (e) {
      // Dossier disparu : on en crée un nouveau.
    }
  }
  const cree = DriveApp.createFolder(DOSSIER_SAUVEGARDES);
  proprietes.setProperty('SAUVEGARDES_ID', cree.getId());
  return cree;
}

function sauvegarderCopie_(fichier) {
  const dossier = dossierSauvegardes_();
  const date = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH.mm.ss');
  fichier.makeCopy(fichier.getName().replace(/\.docx$/i, '') + ' (' + date + ').docx', dossier);
}

// ---------- Modification du texte d'un fichier Word ----------
// On ne reconstruit pas le fichier : seuls les paragraphes modifiés sont réécrits.
// Les images, le smiley et la mise en forme des autres paragraphes restent en place.

// « <w:p> » mais pas « <w:pPr> ».
const MOTIF_PARAGRAPHE = /<w:p(?=[ \/>])[^>]*\/>|<w:p(?=[ >])[^>]*>[\s\S]*?<\/w:p>/g;
// Morceaux de texte d'un paragraphe : texte, tabulation, retour à la ligne simple.
const MOTIF_MORCEAU = /<w:t(?:\s[^>]*)?>[^<]*<\/w:t>|<w:tab\/>|<w:br\/>|<w:cr\/>/g;

function texteParagraphe_(xml) {
  return (xml.match(MOTIF_MORCEAU) || []).map((m) => {
    if (m === '<w:tab/>') return ' ⇥ ';
    if (m === '<w:br/>' || m === '<w:cr/>') return '↵';
    return decoderXml_(m.replace(/^<[^>]*>|<\/w:t>$/g, ''));
  }).join('').replace(/\u00a0/g, ' ').trim();
}

function decoderXml_(texte) {
  const noms = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  return texte.replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (t, c) => {
    if (c.charAt(0) !== '#') return noms[c.toLowerCase()];
    return String.fromCodePoint(/^#x/i.test(c) ? parseInt(c.slice(2), 16) : Number(c.slice(1)));
  });
}

// Les paragraphes qui contiennent du texte, avec leur position dans le XML.
function paragraphes_(doc) {
  if (/<w:txbxContent\b/.test(doc)) throw new Error('Ce fichier contient des zones de texte : modifie-le directement dans Word.');
  if (/<w:(ins|del) /.test(doc)) throw new Error('Ce fichier contient un suivi des modifications : accepte-les d’abord dans Word.');
  if (/<w:(instrText|fldSimple)\b/.test(doc)) {
    // Liens et champs automatiques : leur texte ne peut pas être réécrit sans risque.
    throw new Error('Ce fichier contient des champs automatiques : modifie-le directement dans Word.');
  }
  return [...doc.matchAll(MOTIF_PARAGRAPHE)]
    .map((m) => ({ xml: m[0], debut: m.index, texte: texteParagraphe_(m[0]) }))
    .filter((p) => p.texte);
}

// Le texte d'une ligne, au format XML de Word.
function morceauxXml_(ligne) {
  return ligne.split(/(↵| ?⇥ ?)/).map((m) => {
    if (m === '↵') return '<w:br/>';
    if (m.indexOf('⇥') !== -1) return '<w:tab/>';
    return m ? '<w:t xml:space="preserve">' + echapper_(m) + '</w:t>' : '';
  }).join('');
}

// Réécrit le texte d'un paragraphe, avec la mise en forme de son début.
function reecrire_(xml, ligne) {
  const premier = xml.search(/<w:t[\s>]/);
  let place = false;
  return xml.replace(MOTIF_MORCEAU, (m, position) => {
    if (!place && position === premier) {
      place = true;
      return morceauxXml_(ligne);
    }
    return '';
  });
}

// Un nouveau paragraphe qui reprend la mise en forme d'un paragraphe voisin.
function nouveauParagraphe_(modele, ligne) {
  const pPr = ((modele.match(/<w:pPr>[\s\S]*?<\/w:pPr>/) || [''])[0]).replace(/<w:sectPr[\s\S]*?<\/w:sectPr>|<w:sectPr[^>]*\/>/g, '');
  const passage = (modele.match(/<w:r(?=[ >])[^>]*>(?:(?!<\/w:r>)[\s\S])*?<w:t[\s>]/) || [''])[0];
  const rPr = (passage.match(/<w:rPr>[\s\S]*?<\/w:rPr>/) || [''])[0];
  return '<w:p>' + pPr + '<w:r>' + rPr + morceauxXml_(ligne) + '</w:r></w:p>';
}

// Compare les anciennes et les nouvelles lignes : paires de lignes restées identiques.
function lignesCommunes_(a, b) {
  const n = a.length;
  const m = b.length;
  const t = Array.from({ length: n + 1 }, () => new Array(m + 1).fill(0));
  for (let i = n - 1; i >= 0; i--) {
    for (let j = m - 1; j >= 0; j--) t[i][j] = a[i] === b[j] ? t[i + 1][j + 1] + 1 : Math.max(t[i + 1][j], t[i][j + 1]);
  }
  const paires = [];
  for (let i = 0, j = 0; i < n && j < m;) {
    if (a[i] === b[j]) paires.push([i++, j++]);
    else if (t[i + 1][j] >= t[i][j + 1]) i++;
    else j++;
  }
  return paires;
}

// Ne touche pas à Drive : testable seul. Renvoie le nouveau XML du document.
function modifierTexte_(doc, lignes) {
  const anciens = paragraphes_(doc);
  if (!anciens.length) throw new Error('Aucun texte modifiable dans ce fichier.');
  const remplacements = anciens.map((p) => p.xml); // nouveau contenu de chaque paragraphe
  const apres = anciens.map(() => '');              // paragraphes ajoutés après chacun
  let avant = '';                                    // paragraphes ajoutés avant le premier

  const reperes = lignesCommunes_(anciens.map((p) => p.texte), lignes).concat([[anciens.length, lignes.length]]);
  let i = 0;
  let j = 0;
  reperes.forEach(([finI, finJ]) => {
    // Entre deux lignes inchangées : on modifie, puis on retire ou on ajoute le reste.
    while (i < finI && j < finJ) {
      remplacements[i] = reecrire_(anciens[i].xml, lignes[j]);
      i++;
      j++;
    }
    while (i < finI) {
      const xml = anciens[i].xml;
      const suite = doc.slice(anciens[i].debut + xml.length);
      // On garde le paragraphe (vidé) s'il porte une image ou une mise en page, ou termine une case de tableau.
      const aGarder = /<w:(drawing|pict|object|sym|sectPr)\b|<w:br [^>]*>/.test(xml) || /^\s*<\/w:tc>/.test(suite);
      remplacements[i] = aGarder ? xml.replace(MOTIF_MORCEAU, '') : '';
      i++;
    }
    while (j < finJ) {
      const modele = anciens[Math.max(i - 1, 0)].xml;
      if (i === 0) avant += nouveauParagraphe_(modele, lignes[j]);
      else apres[i - 1] += nouveauParagraphe_(modele, lignes[j]);
      j++;
    }
    i = finI + 1; // la ligne repère reste telle quelle
    j = finJ + 1;
  });

  let resultat = '';
  let curseur = 0;
  anciens.forEach((p, k) => {
    resultat += doc.slice(curseur, p.debut) + (k === 0 ? avant : '') + remplacements[k] + apres[k];
    curseur = p.debut + p.xml.length;
  });
  return resultat + doc.slice(curseur);
}

function ouvrirDocx_(fichier) {
  if (fichier.getMimeType() !== TYPE_DOCX) {
    throw new Error('Le texte ne peut être modifié que dans les fichiers .docx.');
  }
  const parties = Utilities.unzip(fichier.getBlob().setContentType('application/zip'));
  const document = parties.find((p) => p.getName() === 'word/document.xml');
  if (!document) throw new Error('Structure de ce fichier Word non reconnue.');
  return { parties: parties, doc: document.getDataAsString('UTF-8') };
}

// Appelée à l'ouverture de l'écran « Modifier ».
function preparerModification(id) {
  verifierRecette_(lireDossiers_(), id);
  const doc = ouvrirDocx_(DriveApp.getFileById(id)).doc;
  const lignes = paragraphes_(doc).map((p) => p.texte);
  // « empreinte » sert à vérifier que le TEXTE n'a pas changé entre-temps.
  // Elle ne porte que sur le texte : ajouter ou retirer le smiley ne la modifie pas.
  return {
    texte: lignes.join('\n'),
    empreinte: empreinte_(Utilities.newBlob(lignes.join('\n')).getBytes()),
    note: lireNote_(id)
  };
}

// donnees : { id, titre, rubriques[], texte, note, empreinte }
function modifierRecette(donnees) {
  return avecVerrou_(() => {
    const id = donnees.id;
    const dossiers = lireDossiers_();
    const elements = verifierRecette_(dossiers, id);
    const rubriques = validerRubriques_(dossiers, donnees.rubriques);
    const rubriquesAvant = rubriquesDeRecette_(dossiers, elements);
    const nom = nomPropre_(donnees.titre);
    if (!nom) throw new Error('Le titre est obligatoire.');
    let lignes = String(donnees.texte || '').replace(/[\u0000-\u0008\u000b-\u001f]/g, '')
      .split('\n').map((l) => l.trim()).filter(Boolean);
    if (!lignes.length) throw new Error('Le texte de la recette est vide.');
    // La note est facultative : vide, elle est effacée.
    const note = String(donnees.note || '').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').trim();
    if (note.length > NOTE_MAX) throw new Error('Note trop longue (' + NOTE_MAX + ' caractères au maximum).');
    const ancienneNote = lireNote_(id);

    const fichier = DriveApp.getFileById(id);
    const ouvert = ouvrirDocx_(fichier);
    // Contrôle sur le texte seulement (pas sur tout le XML).
    const textesActuels = paragraphes_(ouvert.doc).map((p) => p.texte);
    if (empreinte_(Utilities.newBlob(textesActuels.join('\n')).getBytes()) !== donnees.empreinte) {
      throw new Error('Le fichier a changé depuis l’ouverture. Copie tes changements, annule, puis recommence.');
    }

    const ancienNom = fichier.getName().replace(/\.docx?$/i, '');
    const renommee = nom !== ancienNom;
    if (nomPris_(dossiers, rubriques, nom, id)) throw new Error('Une autre recette porte déjà ce nom dans ces rubriques.');
    // Si la première ligne était le titre, elle suit le nouveau nom.
    if (renommee && lignes[0].toLowerCase() === ancienNom.toLowerCase()) lignes[0] = nom;

    const anciennes = textesActuels; // pour le journal
    const doc = modifierTexte_(ouvert.doc, lignes);
    if (doc !== ouvert.doc) {
      sauvegarderCopie_(fichier);
      const parties = ouvert.parties.map((p) => p.getName() === 'word/document.xml'
        ? Utilities.newBlob('', 'application/xml', p.getName()).setDataFromString(doc, 'UTF-8')
        : p);
      const blob = Utilities.zip(parties, fichier.getName()).setContentType(TYPE_DOCX);
      avecReessais_(() => Drive.Files.update({}, id, blob));
    }
    if (renommee) {
      elements.concat(elements.some((f) => f.id === id) ? [] : [{ id: id }])
        .forEach((f) => DriveApp.getFileById(f.id).setName(nom + '.docx'));
    }
    appliquerRubriques_(dossiers, id, rubriques);

    // La note est enregistrée dans les propriétés de ton compte (pas dans le fichier Word).
    const proprietes = PropertiesService.getUserProperties();
    if (note) proprietes.setProperty('NOTE_' + id, note);
    else proprietes.deleteProperty('NOTE_' + id);

    // Journal : titre, rubriques, note, puis lignes modifiées (la ligne du titre n'est pas comptée deux fois).
    const changements = [];
    if (renommee) changements.push(['m', 'Titre', coupe_(ancienNom), coupe_(nom)]);
    changements.push(...changementsRubriques_(rubriquesAvant, rubriques));
    if (note !== ancienneNote) changements.push(['i', 'Note', note ? (ancienneNote ? 'modifiée' : 'ajoutée') : 'supprimée', '']);
    changements.push(...changementsTexte_(anciennes, lignes).filter((c) =>
      !(renommee && c[0] === 'm' && c[2] === coupe_(ancienNom) && c[3] === coupe_(nom))));
    noterModification_(id, changements);
    return { nom: nom, rubriques: rubriques, version: String(Date.now()), note: note };
  });
}
