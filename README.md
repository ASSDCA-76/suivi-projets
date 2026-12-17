# Suivi des projets — ASSDCA

Application web de suivi des projets de l'Association de Sauvetage et de Secourisme Dieppe Côte d'Albâtre.

- Connexion avec les comptes Microsoft 365 de l'association.
- Les données (projets, tâches, réunions, annuaire) sont enregistrées dans un dossier SharePoint de l'association, via Microsoft Graph. Ce dépôt ne contient que le code : aucune donnée.
- Les droits d'accès sont ceux du dossier SharePoint (lecture ou modification).
- Fonctionne sur ordinateur, tablette et téléphone (installable sur l'écran d'accueil).

Configuration : `config.js` (identifiant de l'annuaire, identifiant de l'application, adresse du dossier SharePoint).
Sans configuration, l'application démarre en mode démonstration (données dans le navigateur).
