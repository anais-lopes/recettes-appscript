// ---------- Le smiley des favoris : celui que l'on retrouve dans tes fichiers ----------

// À LANCER UNE FOIS depuis l'éditeur. Cherche les images présentes dans plusieurs recettes,
// les copie dans le dossier des sauvegardes et choisit la plus fréquente.
// Aucune recette n'est modifiée.
function trouverSmileyFavori() {
  const debut = Date.now();
  const recettes = listerRecettes().recettes;
  recettes.sort(() => Math.random() - 0.5);
  const affichables = Object.values(TYPES_PHOTO);
  const trouvees = {}; // empreinte -> { nombre, image }
  let lus = 0;
  for (const r of recettes) {
    if (Date.now() - debut > 240000) break;
    try {
      const fichier = DriveApp.getFileById(r.id);
      if (fichier.getMimeType() !== TYPE_DOCX) continue;
      const vues = new Set();
      // Pas de taille minimale ici : un smiley est souvent très léger.
      imagesDuDocx_(fichier).filter((i) => affichables.includes(i.type)).forEach((image) => {
        const e = empreinte_(image.octets);
        if (vues.has(e)) return;
        vues.add(e);
        if (!trouvees[e]) trouvees[e] = { empreinte: e, nombre: 0, image: image };
        trouvees[e].nombre++;
      });
      lus++;
    } catch (e) {
      Logger.log(r.nom + ' : ignorée (' + e.message + ')');
    }
  }

  const candidats = Object.values(trouvees)
    .filter((c) => c.nombre >= SEUIL_SMILEY)
    .sort((a, b) => b.nombre - a.nombre)
    .slice(0, 5);
  if (!candidats.length) {
    Logger.log(lus + ' fichiers lus : aucune image affichable répétée.');
    return;
  }

  const dossier = dossierSauvegardes_();
  const liste = candidats.map((c, i) => {
    const extension = c.image.type.split('/')[1];
    const nom = 'smiley-candidat-' + (i + 1) + '.' + extension;
    const copie = dossier.createFile(Utilities.newBlob(c.image.octets, c.image.type, nom));
    Logger.log((i + 1) + ' : ' + nom + ', présent dans ' + c.nombre + ' fichiers');
    return { id: copie.getId(), empreinte: c.empreinte };
  });
  PropertiesService.getScriptProperties().setProperty('SMILEY_CANDIDATS', JSON.stringify(liste));
  retenirSmiley_(liste[0]);
  Logger.log(lus + ' fichiers lus. Le candidat 1 est choisi. Vérifie-le dans « ' + DOSSIER_SAUVEGARDES + ' ».');
}

// Si le candidat 1 n'est pas le bon : change le numéro, enregistre, puis lance cette fonction.
function choisirAutreSmiley() {
  const NUMERO = 2;
  const liste = JSON.parse(PropertiesService.getScriptProperties().getProperty('SMILEY_CANDIDATS') || '[]');
  if (!liste[NUMERO - 1]) throw new Error('Pas de candidat ' + NUMERO + '. Lance d’abord trouverSmileyFavori.');
  retenirSmiley_(liste[NUMERO - 1]);
  Logger.log('Candidat ' + NUMERO + ' choisi.');
}

function retenirSmiley_(candidat) {
  const proprietes = PropertiesService.getScriptProperties();
  // Ce smiley ne doit jamais servir de photo de plat.
  const exclues = new Set(JSON.parse(proprietes.getProperty('SMILEYS') || '[]'));
  exclues.add(candidat.empreinte);
  proprietes.deleteProperty('SMILEY_VARIANTES');
  proprietes.setProperties({
    SMILEY_FAVORI_EMPREINTE: candidat.empreinte,
    SMILEY_FAVORI_ID: candidat.id,
    SMILEYS: JSON.stringify([...exclues]),
    SMILEYS_DATE: String(Date.now())
  });
}

// L'image choisie, sous forme de texte pour la page ('' tant qu'aucune n'est choisie).
function lireSmileyFavori_() {
  const id = PropertiesService.getScriptProperties().getProperty('SMILEY_FAVORI_ID');
  if (!id) return '';
  try {
    const blob = DriveApp.getFileById(id).getBlob();
    return 'data:' + blob.getContentType() + ';base64,' + Utilities.base64Encode(blob.getBytes());
  } catch (e) {
    console.warn('Smiley illisible : ' + e.message);
    return '';
  }
}

// ---------- Le smiley dans le fichier Word des recettes favorites ----------
// Favori ajouté : le smiley est placé à la fin de la première ligne de texte (le titre) du .docx.
// Favori retiré : il est enlevé du fichier (une copie de sauvegarde est faite avant tout retrait).

const TYPES_IMAGE_EXT = { 'image/png': 'png', 'image/jpeg': 'jpeg', 'image/gif': 'gif', 'image/webp': 'webp' };
const COTE_SMILEY_WORD = 432000; // 1,2 cm (360000 = 1 cm) : assez petit pour rester reconnu comme smiley

function smileyFavoriPourWord_() {
  const id = PropertiesService.getScriptProperties().getProperty('SMILEY_FAVORI_ID');
  if (!id) return null;
  const blob = DriveApp.getFileById(id).getBlob();
  return { octets: blob.getBytes(), type: String(blob.getContentType()).split(';')[0] };
}

// Largeur et hauteur de l'image (PNG, GIF, JPEG) ; null si inconnues (le smiley est alors carré).
function dimensionsImage_(octets, type) {
  const o = (i) => octets[i] & 255; // les octets d'Apps Script sont signés
  if (type === 'image/png' && octets.length > 24) {
    return { largeur: (o(16) << 24) | (o(17) << 16) | (o(18) << 8) | o(19), hauteur: (o(20) << 24) | (o(21) << 16) | (o(22) << 8) | o(23) };
  }
  if (type === 'image/gif' && octets.length > 10) {
    return { largeur: o(6) | (o(7) << 8), hauteur: o(8) | (o(9) << 8) };
  }
  if (type === 'image/jpeg') {
    for (let i = 2; i + 9 < octets.length;) {
      if (o(i) !== 0xFF) { i++; continue; }
      const marqueur = o(i + 1);
      if (marqueur >= 0xC0 && marqueur <= 0xCF && marqueur !== 0xC4 && marqueur !== 0xC8 && marqueur !== 0xCC) {
        return { largeur: (o(i + 7) << 8) | o(i + 8), hauteur: (o(i + 5) << 8) | o(i + 6) };
      }
      i += 2 + ((o(i + 2) << 8) | o(i + 3));
    }
  }
  return null;
}

function parties_(parties) {
  const fichiers = {};
  parties.forEach((p) => { fichiers[p.getName()] = p; });
  return fichiers;
}

function ecrireXml_(fichiers, nom, texte) {
  fichiers[nom] = Utilities.newBlob('', 'application/xml', nom).setDataFromString(texte, 'UTF-8');
}

// Renvoie les nouvelles parties du fichier, ou null si le smiley y est déjà.
function ajouterSmileyDocx_(parties, smiley, regles) {
  const fichiers = parties_(parties);
  const CHEMIN_DOC = 'word/document.xml';
  const CHEMIN_RELS = 'word/_rels/document.xml.rels';
  const CHEMIN_TYPES = '[Content_Types].xml';
  if (!fichiers[CHEMIN_DOC] || !fichiers[CHEMIN_RELS] || !fichiers[CHEMIN_TYPES]) throw new Error('Structure de ce fichier Word non reconnue.');
  if (parties.some((p) => /^word\/media\//i.test(p.getName()) && regles.includes(empreinte_(p.getBytes())))) return null;
  const extension = TYPES_IMAGE_EXT[smiley.type];
  if (!extension) throw new Error('Format du smiley non géré (' + smiley.type + ').');

  const doc = fichiers[CHEMIN_DOC].getDataAsString('UTF-8');
  if (/<w:txbxContent\b/.test(doc)) throw new Error('Ce fichier contient des zones de texte : ajoute le smiley directement dans Word.');
  const titre = [...doc.matchAll(MOTIF_PARAGRAPHE)].find((m) => texteParagraphe_(m[0]) && /<\/w:p>$/.test(m[0]));
  if (!titre) throw new Error('Aucune ligne de texte où placer le smiley.');

  let cx = COTE_SMILEY_WORD;
  let cy = COTE_SMILEY_WORD;
  const dim = dimensionsImage_(smiley.octets, smiley.type);
  if (dim && dim.largeur > 0 && dim.hauteur > 0) {
    if (dim.largeur > dim.hauteur) cy = Math.round(COTE_SMILEY_WORD * dim.hauteur / dim.largeur);
    else cx = Math.round(COTE_SMILEY_WORD * dim.largeur / dim.hauteur);
  }
  const idLien = 'rIdSmileyAppli';
  const nom = 'smiley-appli.' + extension;
  // Une image « en ligne » avec un petit espace à gauche, glissée dans le paragraphe du titre.
  const passage = paragrapheImage_(idLien, { cx: cx, cy: cy }, 800000 + Math.floor(Math.random() * 99999))
    .replace(/^<w:p>.*?<\/w:pPr>/, '')
    .replace(/<\/w:p>$/, '')
    .replace('<wp:inline xmlns:wp=', '<wp:inline distT="0" distB="0" distL="91440" distR="0" xmlns:wp=');
  // Paragraphe indépendant, aligné à droite, juste avant le titre.
  const paragrapheSmiley =
    '<w:p><w:pPr><w:jc w:val="right"/></w:pPr>' +
    passage +
    '</w:p>';

  ecrireXml_(
    fichiers,
    CHEMIN_DOC,
    doc.slice(0, titre.index) +
    paragrapheSmiley +
    doc.slice(titre.index)
  );

  ecrireXml_(fichiers, CHEMIN_RELS, fichiers[CHEMIN_RELS].getDataAsString('UTF-8').replace('</Relationships>', () =>
    '<Relationship Id="' + idLien + '" Type="' + TYPE_RELATION_IMAGE + '" Target="media/' + nom + '"/></Relationships>'));
  fichiers['word/media/' + nom] = Utilities.newBlob(smiley.octets, smiley.type, 'word/media/' + nom);
  const types = fichiers[CHEMIN_TYPES].getDataAsString('UTF-8');
  if (!new RegExp('Extension="' + extension + '"', 'i').test(types)) {
    ecrireXml_(fichiers, CHEMIN_TYPES, types.replace('</Types>', '<Default Extension="' + extension + '" ContentType="' + smiley.type + '"/></Types>'));
  }
  return Object.keys(fichiers).map((n) => fichiers[n].setName(n));
}

// Renvoie { parties : nouvelles parties ou null, restant : le smiley est encore dans le fichier }.
function retirerSmileyDocx_(parties, regles) {
  const fichiers = parties_(parties);
  const CHEMIN_DOC = 'word/document.xml';
  const CHEMIN_RELS = 'word/_rels/document.xml.rels';
  if (!fichiers[CHEMIN_DOC] || !fichiers[CHEMIN_RELS]) throw new Error('Structure de ce fichier Word non reconnue.');
  let doc = fichiers[CHEMIN_DOC].getDataAsString('UTF-8');
  let rels = fichiers[CHEMIN_RELS].getDataAsString('UTF-8');

  // Les images du fichier qui sont le smiley.
  const noms = new Set(parties
    .filter((p) => /^word\/media\//i.test(p.getName()) && regles.includes(empreinte_(p.getBytes())))
    .map((p) => p.getName().split('/').pop()));
  if (!noms.size) return { parties: null, restant: false };
  if (/<w:txbxContent\b/.test(doc)) throw new Error('Ce fichier contient des zones de texte : retire le smiley directement dans Word.');

  const ids = new Set();
  (rels.match(/<Relationship\b[^>]*>/g) || []).forEach((lien) => {
    const cible = (lien.match(/Target="([^"]*)"/) || [])[1] || '';
    if (/media\//.test(cible) && noms.has(cible.split('/').pop())) ids.add((lien.match(/Id="([^"]*)"/) || [])[1]);
  });

  // Si le smiley occupe seul un paragraphe, on retire le paragraphe entier.
  // Sinon, on retire uniquement son passage (compatibilité avec les anciens fichiers).
  let retires = 0;

  doc = doc.replace(/<w:p(?=[ >])[^>]*>[\s\S]*?<\/w:p>/g, (paragraphe) => {
    const utilises = [...paragraphe.matchAll(/r:(?:embed|id)="([^"]*)"/g)]
      .map((m) => m[1]);

    if (
      utilises.length &&
      utilises.every((x) => ids.has(x)) &&
      !/<w:t[\s>]/.test(paragraphe)
    ) {
      retires++;
      return '';
    }

    return paragraphe.replace(/<w:r(?=[ >])[^>]*>[\s\S]*?<\/w:r>/g, (passage) => {
      const liens = [...passage.matchAll(/r:(?:embed|id)="([^"]*)"/g)]
        .map((m) => m[1]);

      if (!liens.length || !liens.every((x) => ids.has(x)) || /<w:t[\s>]/.test(passage)) {
        return passage;
      }

      retires++;
      return '';
    });
  });
  const encoreUtilise = (idLien) => doc.indexOf('"' + idLien + '"') !== -1;
  if (!retires) return { parties: null, restant: true };

  // Les liens et les images devenus inutiles sont supprimés aussi.
  ids.forEach((idLien) => {
    if (encoreUtilise(idLien)) return;
    const lien = (rels.match(/<Relationship\b[^>]*>/g) || []).find((l) => l.indexOf('Id="' + idLien + '"') !== -1);
    if (lien) rels = rels.replace(lien, () => '');
  });
  noms.forEach((nom) => {
    const utilise = Object.keys(fichiers).some((n) => /\.rels$/.test(n) &&
      (n === CHEMIN_RELS ? rels : fichiers[n].getDataAsString('UTF-8')).indexOf('media/' + nom + '"') !== -1);
    if (!utilise) delete fichiers['word/media/' + nom];
  });
  ecrireXml_(fichiers, CHEMIN_DOC, doc);
  ecrireXml_(fichiers, CHEMIN_RELS, rels);
  return { parties: Object.keys(fichiers).map((n) => fichiers[n].setName(n)), restant: [...ids].some(encoreUtilise) };
}

// Appelée par definirFavori (qui détient déjà le verrou). Renvoie un message si quelque chose cloche.
function synchroniserSmileyWord_(id, favori) {
  const fichier = DriveApp.getFileById(id);
  if (fichier.getMimeType() !== TYPE_DOCX) {
    return favori ? 'Favori enregistré dans l’application. Le smiley ne peut être ajouté qu’aux fichiers .docx.' : '';
  }
  const regles = reglesSmiley_();
  if (!regles.length) {
    return favori ? 'Favori enregistré, mais aucun smiley n’est choisi : lance trouverSmileyFavori dans l’éditeur.' : '';
  }
  const parties = Utilities.unzip(fichier.getBlob().setContentType('application/zip'));
  let nouvelles = null;
  let avertissement = '';
  if (favori) {
    const smiley = smileyFavoriPourWord_();
    if (!smiley) return 'Favori enregistré, mais le fichier du smiley est introuvable : relance trouverSmileyFavori.';
    nouvelles = ajouterSmileyDocx_(parties, smiley, regles);
  } else {
    const resultat = retirerSmileyDocx_(parties, regles);
    nouvelles = resultat.parties;
    if (resultat.restant) avertissement = 'Favori retiré, mais le smiley est resté dans le fichier Word : retire-le directement dans Word.';
  }
  if (nouvelles) {
    if (!favori) sauvegarderCopie_(fichier);
    Drive.Files.update({}, id, Utilities.zip(nouvelles, fichier.getName()).setContentType(TYPE_DOCX));
  }
  return avertissement;
}