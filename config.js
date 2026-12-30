// Réglages de la galerie. Rien de secret ici : l'identifiant d'application est public par nature.
window.GALERIE_CONFIG = {
  clientId: "916a62b0-0741-4ae8-a02f-dc03da920a82",
  authority: "https://login.microsoftonline.com/consumers",
  // Files.Read.All : lire aussi les dossiers partagés avec soi (invités).
  scopes: ["Files.Read.All", "User.Read"],
  // Demandé seulement sur la page « Gérer les accès » (propriétaire) : créer et retirer des partages.
  scopesAdmin: ["Files.ReadWrite.All", "User.Read"],
  // Adresse publique de l'app, utilisée dans les liens d'invitation.
  urlPublique: "https://zevinci.github.io/galerie/",
  // Liste des invités : dans un dossier NON partagé.
  cheminAcces: "Documents/GalerieAdmin/acces.json",

  // Où se trouve galerie.json dans OneDrive (chemin depuis la racine du OneDrive).
  cheminGalerie: "Documents/Galerie/galerie.json",
  // Repli si « Documents » s'appelle autrement côté cloud : dossier spécial OneDrive.
  galerieSpecial: { dossier: "documents", reste: "Galerie/galerie.json" },

  // Dossier qui contient les photos (D:\OneDrive\Images sur le PC).
  dossierPhotos: "Images",
  // Repli : le dossier spécial « Pictures » de OneDrive, affiché « Images » sous Windows en français.
  photosSpecial: "photos",
};
