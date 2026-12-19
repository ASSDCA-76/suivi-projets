// Configuration de l'application « Suivi des projets » de l'ASSDCA.
// Tant que clientId est vide, l'application fonctionne en MODE DÉMONSTRATION :
// les données sont alors enregistrées uniquement dans le navigateur.
window.APP_CONFIG = {
  // Identifiant de l'annuaire (tenant) Microsoft 365 de l'ASSDCA — Entra ID > Vue d'ensemble
  tenantId: "f5b9fb83-9922-4855-92a2-fda22aeeb876",
  // Identifiant de l'application (client) — Entra ID > Inscriptions d'applications > Suivi des projets
  clientId: "8f86bf1d-45cc-4bad-a587-dd7db05bd5e6",
  // Adresse du dossier SharePoint qui contient les données (copiée depuis la barre d'adresse
  // du navigateur en étant dans le dossier, ou via « Copier le lien »)
  dossierUrl: "https://assdca76200.sharepoint.com/:f:/r/sites/intradoc/Documents%20partages/Forms/AllItems.aspx?id=%2Fsites%2Fintradoc%2FDocuments%20partages%2FDirection%20G%C3%A9n%C3%A9rale%20ASSDCA%2FInstances%2FConseil%20d%27administration%2FProjets%20ASSDCA"
  ,
  // Administrateurs de secours : toujours administrateurs, même si l'annuaire est modifié
  // Application communication : dossier de ses données (même bibliothèque SharePoint) et adresse
  comDossier: "Direction communication/Application communication",
  comUrl: "https://assdca-76.github.io/communication/",
  admins: ["morgan.jovelin@assdca.fr"]
};
