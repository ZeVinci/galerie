// Réglages de la galerie. Rien de secret ici : l'identifiant d'application est public par nature.
window.GALERIE_CONFIG = {
  clientId: "916a62b0-0741-4ae8-a02f-dc03da920a82",
  authority: "https://login.microsoftonline.com/consumers",
  scopes: ["Files.Read", "User.Read"],

  // Où se trouve galerie.json dans OneDrive (chemin depuis la racine du OneDrive).
  cheminGalerie: "Documents/Galerie/galerie.json",
  // Repli si « Documents » s'appelle autrement côté cloud : dossier spécial OneDrive.
  galerieSpecial: { dossier: "documents", reste: "Galerie/galerie.json" },

  // Dossier qui contient les photos (D:\OneDrive\Images sur le PC).
  dossierPhotos: "Images",
  // Repli : le dossier spécial « Pictures » de OneDrive, affiché « Images » sous Windows en français.
  photosSpecial: "photos",
};
