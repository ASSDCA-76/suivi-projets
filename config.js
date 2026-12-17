// Configuration de l'application « Suivi des projets » de l'ASSDCA.
// Tant que clientId est vide, l'application fonctionne en MODE DÉMONSTRATION :
// les données sont alors enregistrées uniquement dans le navigateur.
window.APP_CONFIG = {
  // Identifiant de l'annuaire (tenant) Microsoft 365 de l'ASSDCA — Entra ID > Vue d'ensemble
  tenantId: "",
  // Identifiant de l'application (client) — Entra ID > Inscriptions d'applications > Suivi des projets
  clientId: "",
  // Adresse du dossier SharePoint qui contient les données (copiée depuis la barre d'adresse
  // du navigateur en étant dans le dossier, ou via « Copier le lien »)
  dossierUrl: ""
};
