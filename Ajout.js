// ---------- Enregistrement d'une recette au format Word, photo, import d'Internet ----------

// Appelée par le formulaire.
// donnees : { titre, rubriques[], personnes, temps, ingredients, preparation, note, source, photo }
// photo : null ou { src: 'data:image/jpeg;base64,…', largeur, hauteur }
function enregistrerRecette(donnees) {
  const propre = (t) => String(t || '').replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f]/g, '').trim();
  const lignes = (t) => propre(t).split(/\r?\n/).map((l) => l.trim()).filter(Boolean);

  const nom = nomPropre_(donnees.titre);
  if (!nom) throw new Error('Le titre est obligatoire.');
  const dossiers = lireDossiers_();
  const rubriques = (donnees.rubriques || []).filter((r) => dossiers.parNom.hasOwnProperty(r));
  if (!rubriques.length) throw new Error('Choisis au moins une rubrique.');
  // La note est facultative.
  const note = propre(donnees.note);
  if (note.length > NOTE_MAX) throw new Error('Note trop longue (' + NOTE_MAX + ' caractères au maximum).');

  const verrou = LockService.getUserLock();
  verrou.waitLock(20000); // empêche deux enregistrements en même temps
  try {
    const fichierNom = nom + '.docx';
    if (nomPris_(dossiers, rubriques, nom, null)) throw new Error('Une recette porte déjà ce nom dans une de ces rubriques. Change le titre.');

    let personnes = propre(donnees.personnes);
    if (/^\d+$/.test(personnes)) personnes += ' personnes';
    if (personnes && !/^pour /i.test(personnes)) personnes = 'Pour ' + personnes;

    const contenu = {
      titre: nom,
      personnes: personnes,
      temps: propre(donnees.temps),
      source: propre(donnees.source),
      ingredients: lignes(donnees.ingredients),
      etapes: lignes(donnees.preparation),
      photo: donnees.photo ? lirePhotoEnvoyee_(donnees.photo) : null
    };

    const cree = Drive.Files.create(
      { name: fichierNom, mimeType: TYPE_DOCX, parents: [dossierCible_(dossiers, rubriques[0])] },
      creerDocx_(contenu)
    );
    // La note reste dans les propriétés de ton compte : elle n'est pas écrite dans le fichier Word.
    if (note) PropertiesService.getUserProperties().setProperty('NOTE_' + cree.id, note);
    // Les autres rubriques reçoivent un raccourci vers ce même fichier.
    let ajoutees = [rubriques[0]];
    let avertissement = '';
    rubriques.slice(1).forEach((r) => {
      try {
        creerRaccourci_(fichierNom, dossierCible_(dossiers, r), cree.id);
        ajoutees.push(r);
      } catch (e) {
        avertissement = 'Recette enregistrée, mais pas ajoutée à toutes les rubriques : ' + e.message;
      }
    });
    return {
      recette: { id: cree.id, nom: nom, type: TYPE_DOCX, version: String(Date.now()), rubriques: ajoutees, favori: false },
      avertissement: avertissement
    };
  } finally {
    verrou.releaseLock();
  }
}

// ---------- Fabrication du fichier Word ----------
// Un .docx est une archive zip contenant quelques fichiers XML.

function lirePhotoEnvoyee_(photo) {
  const m = String(photo.src).match(/^data:image\/jpeg;base64,(.+)$/);
  const largeur = Number(photo.largeur);
  const hauteur = Number(photo.hauteur);
  if (!m || !(largeur > 0) || !(hauteur > 0)) throw new Error('Photo invalide.');
  return { octets: Utilities.base64Decode(m[1]), largeur: largeur, hauteur: hauteur };
}

function echapper_(texte) {
  return String(texte).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

// Un paragraphe en noir. Options : taille (points), gras, souligne, centre (sinon à gauche),
// avant / apres (espace avant et après le paragraphe, en points).
function paragraphe_(texte, o) {
  o = o || {};
  const pPr = '<w:pPr><w:spacing w:before="' + (o.avant || 0) * 20 + '" w:after="' + (o.apres || 0) * 20 + '"/>' +
    '<w:jc w:val="' + (o.centre ? 'center' : 'left') + '"/></w:pPr>';
  const rPr = '<w:rPr>' + (o.gras ? '<w:b/>' : '') + '<w:color w:val="000000"/>' +
    '<w:sz w:val="' + (o.taille || 12) * 2 + '"/>' + (o.souligne ? '<w:u w:val="single"/>' : '') + '</w:rPr>';
  return '<w:p>' + pPr + '<w:r>' + rPr + '<w:t xml:space="preserve">' + echapper_(texte) + '</w:t></w:r></w:p>';
}

// Dimensions de l'image dans Word : 9 cm de large et 7 cm de haut au maximum (360000 = 1 cm).
function dimensions_(photo) {
  const echelle = Math.min(3240000 / photo.largeur, 2520000 / photo.hauteur);
  return { cx: Math.round(photo.largeur * echelle), cy: Math.round(photo.hauteur * echelle) };
}

// numero : identifiant unique de l'image dans le document.
function paragrapheImage_(idRelation, taille, numero) {
  const ext = 'cx="' + taille.cx + '" cy="' + taille.cy + '"';
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  return '<w:p><w:pPr><w:spacing w:before="0" w:after="200"/><w:jc w:val="center"/></w:pPr><w:r><w:drawing>' +
    '<wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing">' +
    '<wp:extent ' + ext + '/><wp:docPr id="' + numero + '" name="Photo ' + numero + '"/>' +
    '<a:graphic xmlns:a="' + A + '"><a:graphicData uri="' + PIC + '">' +
    '<pic:pic xmlns:pic="' + PIC + '">' +
    '<pic:nvPicPr><pic:cNvPr id="' + numero + '" name="photo.jpeg"/><pic:cNvPicPr/></pic:nvPicPr>' +
    '<pic:blipFill><a:blip xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" r:embed="' + idRelation + '"/>' +
    '<a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ' + ext + '/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
    '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
}

const TYPE_RELATION_IMAGE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/image';

function xml_(nom, contenu) {
  return Utilities.newBlob('', 'application/xml', nom)
    .setDataFromString('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + contenu, 'UTF-8');
}

function creerDocx_(r) {
  // Titre : centré, noir, gras, police 14. Puis la photo, centrée.
  let corps = paragraphe_(r.titre, { taille: 14, gras: true, centre: true, apres: 10 });
  if (r.photo) corps += paragrapheImage_('rIdPhoto', dimensions_(r.photo), 1);
  // Lignes facultatives (seulement si elles sont remplies). Placées avant les ingrédients,
  // elles ne sont pas prises pour des étapes à la lecture.
  if (r.personnes) corps += paragraphe_(r.personnes, { taille: 12 });
  if (r.temps) corps += paragraphe_('Temps : ' + r.temps, { taille: 12 });
  if (r.source) corps += paragraphe_('Source : ' + r.source, { taille: 9 });
  // Titres de section : gras, noir, souligné, à gauche. Listes : texte simple, une ligne par élément.
  corps += paragraphe_('Ingrédients :', { taille: 12, gras: true, souligne: true, avant: 6, apres: 4 });
  corps += r.ingredients.map((t) => paragraphe_(t, { taille: 12 })).join('');
  // Une ligne d'espace avant « Préparation », puis un espace entre chaque étape.
  corps += paragraphe_('Préparation :', { taille: 12, gras: true, souligne: true, avant: 14, apres: 6 });
  corps += r.etapes.map((t) => paragraphe_(t, { taille: 12, apres: 12 })).join('');

  const fichiers = [
    xml_('[Content_Types].xml',
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="jpeg" ContentType="image/jpeg"/>' +
      '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
      '</Types>'),
    xml_('_rels/.rels',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
      '</Relationships>'),
    xml_('word/document.xml',
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + corps +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134"/></w:sectPr>' +
      '</w:body></w:document>')
  ];
  if (r.photo) {
    fichiers.push(xml_('word/_rels/document.xml.rels',
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rIdPhoto" Type="' + TYPE_RELATION_IMAGE + '" Target="media/photo-appli.jpeg"/>' +
      '</Relationships>'));
    fichiers.push(Utilities.newBlob(r.photo.octets, 'image/jpeg', 'word/media/photo-appli.jpeg'));
  }
  return Utilities.zip(fichiers, r.titre + '.docx').setContentType(TYPE_DOCX);
}

// ---------- Changer la photo d'une recette existante (.docx uniquement) ----------
// Seule la photo du plat est remplacée : le texte, le smiley et la mise en page restent.
function changerPhoto(id, envoi) {
  const photo = lirePhotoEnvoyee_(envoi);
  const fichier = DriveApp.getFileById(id);
  if (fichier.getMimeType() !== TYPE_DOCX) throw new Error('Seuls les fichiers .docx peuvent être modifiés par l’application.');

  const verrou = LockService.getUserLock();
  verrou.waitLock(20000);
  try {
    const ancienne = choisirPhoto_(imagesDuDocx_(fichier));
    const parties = Utilities.unzip(fichier.getBlob().setContentType('application/zip'));
    const nouveau = remplacerDansDocx_(parties, ancienne ? ancienne.nom : null, photo);
    const blob = Utilities.zip(nouveau, fichier.getName()).setContentType(TYPE_DOCX);
    sauvegarderCopie_(fichier);
    // Même fichier, même identifiant : favoris et raccourcis restent valables.
    avecReessais_(() => Drive.Files.update({}, id, blob));
    noterModification_(id, [['i', 'Photo', 'remplacée', '']]);
    return String(Date.now());
  } finally {
    verrou.releaseLock();
  }
}

function remplacerDansDocx_(parties, ancienNom, photo) {
  const fichiers = {};
  parties.forEach((p) => { fichiers[p.getName()] = p; });
  const lire = (n) => fichiers[n].getDataAsString('UTF-8');
  const ecrire = (n, t) => {
    fichiers[n] = Utilities.newBlob('', 'application/xml', n).setDataFromString(t, 'UTF-8');
  };

  const CHEMIN_DOC = 'word/document.xml';
  const CHEMIN_RELS = 'word/_rels/document.xml.rels';
  if (!fichiers[CHEMIN_DOC] || !fichiers[CHEMIN_RELS]) throw new Error('Structure de ce fichier Word non reconnue.');
  let doc = lire(CHEMIN_DOC);
  let rels = lire(CHEMIN_RELS);

  const nouveauNom = 'photo-appli-' + Date.now() + '.jpeg';
  fichiers['word/media/' + nouveauNom] = Utilities.newBlob(photo.octets, 'image/jpeg', 'word/media/' + nouveauNom);

  // Les liens du document qui pointent vers l'ancienne photo.
  const liens = (rels.match(/<Relationship\b[^>]*>/g) || []).filter((l) => {
    const cible = (l.match(/Target="([^"]*)"/) || [])[1] || '';
    return ancienNom && cible.split('/').pop() === ancienNom;
  });

  if (liens.length) {
    liens.forEach((lien) => {
      rels = rels.replace(lien, () => lien.replace(/Target="[^"]*"/, 'Target="media/' + nouveauNom + '"'));
      const idLien = lien.match(/Id="([^"]*)"/)[1];
      // Même largeur qu'avant, hauteur ajustée aux proportions de la nouvelle photo (sans recadrage).
      doc = doc.replace(/<w:drawing>[\s\S]*?<\/w:drawing>/g, (dessin) => {
        if (dessin.indexOf('r:embed="' + idLien + '"') === -1 || (dessin.match(/<pic:pic\b/g) || []).length !== 1) return dessin;
        const taille = dessin.match(/<wp:extent cx="(\d+)"/);
        if (!taille) return dessin;
        const cx = Number(taille[1]);
        const cy = Math.round(cx * photo.hauteur / photo.largeur);
        return dessin.replace(/<(wp:extent|a:ext) cx="\d+" cy="\d+"/g, (t, balise) => '<' + balise + ' cx="' + cx + '" cy="' + cy + '"')
          .replace(/<a:srcRect\b[^>]*\/>/g, ''); // retire l'ancien recadrage
      });
    });
    // L'ancienne image est supprimée seulement si plus rien d'autre ne l'utilise.
    const utilisee = Object.keys(fichiers).some((n) =>
      /\.rels$/.test(n) && (n === CHEMIN_RELS ? rels : lire(n)).indexOf('media/' + ancienNom + '"') !== -1);
    if (!utilisee) delete fichiers['word/media/' + ancienNom];
  } else {
    // Pas encore de photo : on l'ajoute à la fin du document.
    const idLien = 'rIdAppli' + Date.now();
    rels = rels.replace('</Relationships>', () =>
      '<Relationship Id="' + idLien + '" Type="' + TYPE_RELATION_IMAGE + '" Target="media/' + nouveauNom + '"/></Relationships>');
    const image = paragrapheImage_(idLien, dimensions_(photo), 900000 + Math.floor(Math.random() * 99999));
    let position = doc.lastIndexOf('</w:body>');
    const section = doc.lastIndexOf('<w:sectPr');
    // La mise en page finale (sectPr) doit rester le dernier élément du document.
    if (section !== -1 && doc.indexOf('</w:p>', section) === -1) position = section;
    if (position === -1) throw new Error('Structure de ce fichier Word non reconnue.');
    doc = doc.slice(0, position) + image + doc.slice(position);
  }

  const CHEMIN_TYPES = '[Content_Types].xml';
  let types = lire(CHEMIN_TYPES);
  if (!/Extension="jpeg"/i.test(types)) {
    types = types.replace('</Types>', '<Default Extension="jpeg" ContentType="image/jpeg"/></Types>');
    ecrire(CHEMIN_TYPES, types);
  }
  ecrire(CHEMIN_DOC, doc);
  ecrire(CHEMIN_RELS, rels);
  return Object.keys(fichiers).map((n) => fichiers[n].setName(n));
}

// ---------- Import depuis Internet ----------
// La plupart des sites de cuisine décrivent leurs recettes dans un bloc caché
// au format standard « schema.org/Recipe » (JSON-LD) : c'est lui qu'on lit.

const TAILLE_MAX_IMAGE = 8 * 1024 * 1024;

// À lancer une fois depuis l'éditeur pour accorder l'accès à Internet.
function autoriserInternet() {
  Logger.log(UrlFetchApp.fetch('https://www.google.com').getResponseCode());
}

function telecharger_(url) {
  const reponse = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: { 'Accept-Language': 'fr-FR,fr;q=0.9' }
  });
  const code = reponse.getResponseCode();
  if (code !== 200) throw new Error('Le site a refusé la demande (code ' + code + ').');
  return reponse;
}

// Appelée par la page. Ne crée rien dans Drive : le résultat est à relire avant d'enregistrer.
function importerRecette(url) {
  url = String(url || '').trim();
  if (!/^https?:\/\/[^\s]+$/i.test(url)) throw new Error('Colle une adresse commençant par https://');
  const html = telecharger_(url).getContentText();
  const recette = analyserPage_(html);
  recette.source = url;
  recette.photo = '';
  recette.message = recette.complet ? '' :
    'Ce site ne fournit pas toutes les informations : complète les champs vides.';

  if (recette.image) {
    try {
      const blob = telecharger_(adresseAbsolue_(recette.image, url)).getBlob();
      const type = String(blob.getContentType()).split(';')[0];
      const octets = blob.getBytes();
      if (/^image\/(jpeg|png|webp|gif)$/.test(type) && octets.length <= TAILLE_MAX_IMAGE) {
        recette.photo = 'data:' + type + ';base64,' + Utilities.base64Encode(octets);
      }
    } catch (e) {
      console.warn('Image non récupérée : ' + e.message);
    }
  }
  delete recette.image;
  return recette;
}

function adresseAbsolue_(adresse, page) {
  if (/^https?:\/\//i.test(adresse)) return adresse;
  if (adresse.indexOf('//') === 0) return 'https:' + adresse;
  const base = page.match(/^https?:\/\/[^\/?#]+/i)[0];
  return base + (adresse.charAt(0) === '/' ? '' : '/') + adresse;
}

function decoder_(texte) {
  const noms = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', eacute: 'é', egrave: 'è', ecirc: 'ê',
    agrave: 'à', acirc: 'â', ccedil: 'ç', ocirc: 'ô', icirc: 'î', ucirc: 'û', ugrave: 'ù', deg: '°',
    rsquo: '’', lsquo: '‘', oelig: 'œ', frac12: '½', frac14: '¼', frac34: '¾', hellip: '…' };
  return String(texte).replace(/&(#x[0-9a-f]+|#\d+|\w+);/gi, (tout, code) => {
    if (code.charAt(0) !== '#') return noms.hasOwnProperty(code) ? noms[code] : tout;
    const n = /^#x/i.test(code) ? parseInt(code.slice(2), 16) : parseInt(code.slice(1), 10);
    return n <= 0x10ffff ? String.fromCodePoint(n) : tout;
  });
}

// Retire les balises HTML et les espaces en trop.
function nettoyer_(valeur) {
  return decoder_(decoder_(String(valeur || '')).replace(/<[^>]*>/g, ' ')).replace(/\s+/g, ' ').trim();
}

// Cherche l'objet de type « Recipe », même imbriqué.
function chercherRecette_(noeud) {
  if (!noeud || typeof noeud !== 'object') return null;
  if ([].concat(noeud['@type']).indexOf('Recipe') !== -1) return noeud;
  for (const cle of Object.keys(noeud)) {
    const trouve = chercherRecette_(noeud[cle]);
    if (trouve) return trouve;
  }
  return null;
}

// Les étapes peuvent être un texte, une liste, ou des sections contenant des listes.
function etapes_(valeur) {
  if (!valeur) return [];
  if (typeof valeur === 'string') {
    return valeur.replace(/<\/(p|li)>|<br\s*\/?>/gi, '\n').split(/\n+/).map(nettoyer_).filter(Boolean);
  }
  if (Array.isArray(valeur)) return [].concat(...valeur.map(etapes_));
  if (valeur.itemListElement) return etapes_(valeur.itemListElement);
  return etapes_(valeur.text || valeur.name);
}

function image_(valeur) {
  if (!valeur) return '';
  if (typeof valeur === 'string') return decoder_(valeur);
  if (Array.isArray(valeur)) return image_(valeur[0]);
  return image_(valeur.url || valeur.contentUrl);
}

// « PT1H30M » devient « 1 h 30 min ».
function duree_(iso) {
  const m = String(iso || '').match(/^P(?:(\d+)D)?(?:T(?:(\d+)H)?(?:(\d+)M)?(?:\d+S)?)?$/i);
  if (!m) return '';
  const total = (Number(m[1] || 0) * 24 + Number(m[2] || 0)) * 60 + Number(m[3] || 0);
  const h = Math.floor(total / 60);
  const min = total % 60;
  return [h ? h + ' h' : '', min ? min + ' min' : ''].filter(Boolean).join(' ');
}

// Informations de partage de la page (titre, image), utilisées en secours.
function meta_(html, nom) {
  const balise = (html.match(/<meta\b[^>]*>/gi) || []).find((b) => b.indexOf('"' + nom + '"') !== -1 || b.indexOf("'" + nom + "'") !== -1);
  const m = balise && balise.match(/content\s*=\s*(?:"([^"]*)"|'([^']*)')/i);
  return m ? decoder_(m[1] || m[2] || '') : '';
}

// Ne touche pas à Internet : testable seul.
function analyserPage_(html) {
  const blocs = /<script\b[^>]*type\s*=\s*["']?application\/ld\+json["']?[^>]*>([\s\S]*?)<\/script>/gi;
  let r = null;
  let m;
  while (!r && (m = blocs.exec(html))) {
    try {
      r = chercherRecette_(JSON.parse(m[1].replace(/[\u0000-\u001f]+/g, ' ').trim()));
    } catch (e) {
      // Bloc mal écrit par le site : on passe au suivant.
    }
  }
  r = r || {};
  const ingredients = [].concat(r.recipeIngredient || r.ingredients || []).map(nettoyer_).filter(Boolean);
  const etapes = etapes_(r.recipeInstructions);
  // « 4 » et « 4 personnes » sont parfois donnés ensemble : on garde le plus détaillé.
  const parts = [].concat(r.recipeYield || []).map(nettoyer_).sort((a, b) => b.length - a.length)[0] || '';
  let temps = duree_(r.totalTime);
  if (!temps) {
    temps = [['Préparation', r.prepTime], ['cuisson', r.cookTime]]
      .map(([libelle, v]) => duree_(v) && libelle + ' ' + duree_(v)).filter(Boolean).join(', ');
  }
  const titre = (html.match(/<title[^>]*>([\s\S]*?)<\/title>/i) || [])[1];
  return {
    titre: nettoyer_(r.name) || nettoyer_(meta_(html, 'og:title')) || nettoyer_(titre),
    personnes: parts,
    temps: temps,
    ingredients: ingredients,
    etapes: etapes,
    image: image_(r.image) || meta_(html, 'og:image'),
    complet: ingredients.length > 0 && etapes.length > 0
  };
}
