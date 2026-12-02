// Logo et icônes de l'appli, rangés dans un dossier Drive à part.
// Propriété de script à créer : DOSSIER_IMAGES = identifiant de ce dossier.
// Renvoie { nom du fichier sans extension : image sous forme de texte }.
const TAILLE_MAX_ICONE = 300 * 1024; // en octets

function lireImagesAppli() {
  const id = PropertiesService.getScriptProperties().getProperty('DOSSIER_IMAGES');
  const images = {};
  if (!id) return images;
  const fichiers = DriveApp.getFolderById(id).getFiles();
  while (fichiers.hasNext()) {
    const fichier = fichiers.next();
    const m = fichier.getName().match(/^(.*)\.(svg|png)$/i);
    if (!m) continue;
    if (fichier.getSize() > TAILLE_MAX_ICONE) {
      console.warn('Image trop lourde, ignorée : ' + fichier.getName());
      continue;
    }
    const type = m[2].toLowerCase() === 'svg' ? 'image/svg+xml' : 'image/png';
    images[m[1]] = 'data:' + type + ';base64,' + Utilities.base64Encode(fichier.getBlob().getBytes());
  }
  return images;
}

function diagnosticImages() {
  const id = PropertiesService.getScriptProperties().getProperty('DOSSIER_IMAGES');
  if (!id) {
    Logger.log('La propriété DOSSIER_IMAGES est introuvable.');
    return;
  }
  const dossier = DriveApp.getFolderById(id);
  Logger.log('Dossier lu : ' + dossier.getName());
  const fichiers = dossier.getFiles();
  while (fichiers.hasNext()) {
    const f = fichiers.next();
    Logger.log('Fichier : "' + f.getName() + '" | ' + f.getMimeType() + ' | ' + Math.round(f.getSize() / 1024) + ' Ko');
  }
  Logger.log('Images reconnues : ' + (Object.keys(lireImagesAppli()).join(', ') || 'aucune'));
}