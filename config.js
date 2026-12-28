// Réglages de l'appli « Territoires TREMPLIN » (FEMAS HDF).
// Ces identifiants ne sont pas des secrets : ils désignent l'appli inscrite dans Entra ID et les données du site TREMPLIN.
// Les droits restent ceux de la personne connectée sur le site SharePoint.
window.TRCONFIG = {
  clientId: '4acfd71e-6c3d-474b-89a8-21de87ef8a43',                                   // Entra ID : inscription d'application « TREMPLIN »
  tenantId: '2fd5f607-3a7c-4f83-bcf4-f93150a483d3',           // annuaire Femas hauts de France
  siteId: 'femashdf.sharepoint.com,e33c20d2-5500-4704-b775-854813217610,8f43a42e-065b-4db6-ac8f-c2174819193d', // site TREMPLIN
  listId: '684f7caa-5913-4c22-85cf-57cee5a401d8',             // liste « Suivi territoires »
  driveId: 'b!0iA84wBVBEe3dYVIEyF2EC6kQ49bBrZNrI_CF0gZGT2x4NvSLsGhRZ6Dc9suSmzB', // bibliothèque Documents du site TREMPLIN
  p2ItemId: '01U6HL52EHP2GIYCJC2ZFJNJBKWXZFDXP3',            // Tableau_de_bord_TREMPLIN.xlsx : LECTURE SEULE
  similiPath: 'Simili_MSP_202609.xlsx',                       // listing ARS simili MSP par défaut (lecture)
  similiImportPath: '00 - Pilotage/01 - Tableaux de pilotage/simili-source.json',   // autre source chargée depuis l'appli
  equipesPath: '00 - Pilotage/01 - Tableaux de pilotage/equipes-projets.json',      // équipes-projets
  rafraichir: 300000,                                         // relecture de la liste toutes les 5 minutes
  scopes: ['User.Read', 'Sites.ReadWrite.All']
};
