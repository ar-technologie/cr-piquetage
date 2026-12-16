// Configuration de l'application — à remplir une seule fois par l'administrateur.
// Tant que clientId est vide, l'application tourne en MODE DÉMO (dossiers fictifs, rien n'est envoyé).
window.CR_CONFIG = {
  // Inscription de l'application dans Microsoft Entra ID (Azure AD)
  tenantId: "a5abdd6f-07c0-436b-a411-ba8b17f78533",   // ID de l'annuaire AR-TECHNOLOGIE
  clientId: "e2bc46a4-ab69-4b39-858d-2479f04175cf",   // ID d'application (client) de « CR Piquetage »

  // Emplacement des dossiers chantier dans SharePoint
  spHost: "artechnologie13.sharepoint.com",          // nom d'hôte SharePoint
  sitePath: "/sites/Bureaud'tudeAR-TECHNOLOGIE",     // site « Bureau d'étude AR-TECHNOLOGIE »
  library: "DOSSIER POI",                           // bibliothèque
  // Dossiers qui contiennent un sous-dossier par chantier (l'appli cherche dans tous)
  rootFolders: ["BEIN", "MDM-DAX/SPI", "SPI AQ SOG", "ROD", "MEN-ROD", "OCC - LR - PRM", "QPR - CRO", "BAY", "PAU"],

  // Où ranger les CR dans chaque dossier chantier
  crSubfolder: "CR Piquetage",

  // Planning : objet (ou texte) du mail envoyé la veille aux piqueteurs
  planningSearch: "PLANNING DES INTERVENTIONS",

  // Photos
  maxPhotoSide: 2560,      // taille max (px) du grand côté
  jpegQuality: 0.88
};
