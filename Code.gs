const CODE_PIN_SECURITE = "1234";

function doGet(e) {
  const page = (e && e.parameter && e.parameter.page) ? e.parameter.page : "app";

  // Page de diagnostic minimale : n'affiche RIEN de l'interface habituelle, ne fait qu'appeler
  // apiObtenirDonneesGlobales() et montrer soit le résultat (avec le nombre de lignes par table),
  // soit l'erreur exacte. Sert à trancher rapidement entre un problème côté serveur (Apps
  // Script/Google Sheet) et un problème côté navigateur, sans dépendre de toute la complexité de
  // l'interface principale qui pourrait masquer l'erreur réelle.
  if (page === "diagnostic") {
    return HtmlService.createHtmlOutputFromFile('Diagnostic')
        .setTitle('WaterFlow Signal - Diagnostic')
        .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  }

  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('WaterFlow Manager - Supervision')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function genererUUID() { return Utilities.getUuid(); }

function normaliserHeader(h) {
  if (!h) return "";
  let clean = h.toString().trim().toUpperCase();

  // On sépare les commentaires ou parenthèses type "ID_RESEAU (UUID)" -> "ID_RESEAU"
  clean = clean.split(/[\s\(\[\{]/)[0];
  clean = clean.replace(/[^A-Z0-9_]/g, "");

  // Uniquement les alias indispensables pour l'historique des relevés :
  if (clean === "UL") return "UUID_EQUIPEMENT";
  if (clean === "ID") return "ID_RELEVE";

  return clean;
}

function formaterTableau(fluxData) {
  if (!fluxData || fluxData.length <= 1) return [];
  const enTetes = fluxData[0].map(h => normaliserHeader(h));

  let lignes = [];
  for (let i = 1; i < fluxData.length; i++) {
    let obj = {};
    for (let j = 0; j < enTetes.length; j++) {
      if (enTetes[j]) {
        let valeur = fluxData[i][j];
        if (valeur instanceof Date) {
          valeur = Utilities.formatDate(valeur, Session.getScriptTimeZone(), "yyyy-MM-dd'T'HH:mm:ss");
        }
        obj[enTetes[j]] = valeur;
      }
    }
    lignes.push(obj);
  }
  return lignes;
}

function safeGetValues(sheetName) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Script non lié au Sheet.");
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() === 0) return [];
  return sheet.getDataRange().getValues();
}

// Crée une colonne si elle n'existe pas encore dans l'onglet (migration silencieuse).
function assurerColonne(sheet, headersClean, nomColonne) {
  let idx = headersClean.indexOf(nomColonne);
  if (idx === -1) {
    const nouvelleCol = sheet.getLastColumn() + 1;
    sheet.getRange(1, nouvelleCol).setValue(nomColonne);
    headersClean.push(nomColonne);
    idx = nouvelleCol - 1;
  }
  return idx;
}

// Crée un onglet avec ses en-têtes s'il n'existe pas encore (migration silencieuse).
function assurerFeuille(nomFeuille, enTetes) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(nomFeuille);
  if (!sheet) {
    sheet = ss.insertSheet(nomFeuille);
    sheet.appendRow(enTetes);
  }
  return sheet;
}

function assurerFeuilleNotes() {
  const sheet = assurerFeuille("DB_NOTES_EQUIPEMENTS", ["ID_NOTE", "UUID_EQUIPEMENT", "TYPE", "TEXTE", "DATE_CREATION", "DATE_EXPIRATION", "AUTEUR", "PHOTO_URL"]);
  const headersClean = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => normaliserHeader(h));
  assurerColonne(sheet, headersClean, "PHOTO_URL");
  return sheet;
}

function assurerFeuilleActions() {
  const sheet = assurerFeuille("DB_ACTIONS", ["ID_ACTION", "TITRE", "CATEGORIE", "RESEAU_ID", "EQUIPEMENT_ID", "RESPONSABLE", "PRIORITE", "STATUT", "DATE_CREATION", "DATE_PREVUE", "DATE_CLOTURE", "AUTEUR"]);
  // Migration silencieuse : lien direct vers un équipement précis, pour une traçabilité de bout
  // en bout réseau > sous-système > équipement > intervention (les feuilles déjà existantes
  // n'ont pas cette colonne au départ).
  const headersClean = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => normaliserHeader(h));
  assurerColonne(sheet, headersClean, "EQUIPEMENT_ID");
  // Une action peut être rattachée à une autre comme sous-intervention (ex : plusieurs suivis
  // ouverts en parallèle pour un même incident initial).
  assurerColonne(sheet, headersClean, "ACTION_PARENT_ID");
  // Traçabilité vers le signalement d'origine (WaterFlow Signal) quand l'action est née d'un
  // signalement converti plutôt que créée directement.
  assurerColonne(sheet, headersClean, "ID_SIGNALEMENT_ORIGINE");
  // Localisation/GPS/déclarant : reprises depuis le signalement d'origine au moment de la
  // conversion (voir apiConvertirSignalementEnAction), pour ne pas perdre en Suivi une info
  // essentielle sur le terrain — sinon le technicien qui prend l'action ne sait plus où aller.
  // Disponibles aussi pour une action créée directement (voir apiCreerAction).
  assurerColonne(sheet, headersClean, "LOCALISATION_LIBRE");
  assurerColonne(sheet, headersClean, "COORDONNEES_GPS");
  assurerColonne(sheet, headersClean, "DECLARANT_ORIGINE");
  return sheet;
}

// Table d'intake des signalements (WaterFlow Signal) : quiconque repère quelque chose d'anormal
// sur le terrain (résurgence suspecte, trop-plein, odeur...) peut le consigner ici SANS avoir
// besoin de connaître la topologie exacte du réseau — le rattachement précis à un réseau/
// équipement se fait au moment du triage (voir apiConvertirSignalementEnAction), pas à la saisie.
function assurerFeuilleSignalements() {
  return assurerFeuille("DB_SIGNALEMENTS", [
    "ID_SIGNALEMENT", "DATE_SIGNALEMENT", "DECLARANT", "DESCRIPTION", "LOCALISATION_LIBRE",
    "COORDONNEES_GPS", "DOMAINE", "RESEAU_ID_SUGGERE", "EQUIPEMENT_ID_SUGGERE", "URGENCE",
    "STATUT", "ID_ACTION_LIEE", "DATE_TRAITEMENT", "TRAITE_PAR", "MOTIF_REJET"
  ]);
}

function assurerFeuilleActionsJournal() {
  const sheet = assurerFeuille("DB_ACTIONS_JOURNAL", ["ID_ENTREE", "ID_ACTION", "DATE", "AUTEUR", "TYPE", "TEXTE", "PHOTO_URL"]);
  const headersClean = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => normaliserHeader(h));
  assurerColonne(sheet, headersClean, "PHOTO_URL");
  return sheet;
}

function assurerFeuilleParametres() {
  return assurerFeuille("DB_PARAMETRES", ["CLE", "VALEUR"]);
}

function assurerFeuilleHistoriqueStatuts() {
  return assurerFeuille("DB_HISTORIQUE_STATUTS", ["ID_ENTREE", "UUID_EQUIPEMENT", "ANCIEN_STATUT", "NOUVEAU_STATUT", "DATE", "AUTEUR"]);
}

function assurerFeuilleIntervenants() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_INTERVENANTS");
  if (sheet) {
    // Migration silencieuse : coordonnées de contact, pour pouvoir envoyer un mail/SMS
    // directement à un intervenant plutôt que de ressaisir son adresse à chaque fois.
    const headersClean = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => normaliserHeader(h));
    assurerColonne(sheet, headersClean, "EMAIL");
    assurerColonne(sheet, headersClean, "TELEPHONE");
    return sheet;
  }
  // Première création : on amorce avec quelques noms usuels pour éviter une liste vide.
  const nouvelleSheet = assurerFeuille("DB_INTERVENANTS", ["ID_INTERVENANT", "NOM", "EMAIL", "TELEPHONE"]);
  nouvelleSheet.appendRow([genererUUID(), "Veolia", "", ""]);
  nouvelleSheet.appendRow([genererUUID(), "Eurenco", "", ""]);
  return nouvelleSheet;
}

function assurerFeuilleReseaux() {
  const sheet = assurerFeuille("DB_RESEAUX", ["ID_RESEAU", "NOM", "DESCRIPTION", "STATUT"]);
  // Migration silencieuse : permet de rattacher la racine d'un réseau à un équipement d'un
  // AUTRE réseau (ex : le réseau "Eau filtrée" prend sa source sur un équipement du réseau
  // "Eau brute"), sans toucher au modèle existant où DB_TOPOLOGIE reste interne à un réseau.
  const headersClean = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => normaliserHeader(h));
  assurerColonne(sheet, headersClean, "RATTACHE_A_UUID_EQUIPEMENT");
  // DOMAINE : "EAU_POTABLE" ou "ASSAINISSEMENT". Sert au filtre global de l'application
  // (sélecteur en en-tête) pour ne jamais mélanger les deux réseaux dans les vues. Un réseau
  // sans domaine renseigné est traité comme "EAU_POTABLE" par défaut (comportement WaterFlow
  // d'origine, où tous les réseaux existants étaient de l'eau potable).
  assurerColonne(sheet, headersClean, "DOMAINE");
  return sheet;
}

// Associations entre réseaux (ex : un réseau "Général" associé à Eau brute/Eau filtrée/Forage/AEP)
// : sert de passerelle d'information — une note générale/arrêt saisi sur le réseau source
// remonte aussi dans les rapports des réseaux associés.
function assurerFeuilleReseauAssociations() {
  return assurerFeuille("DB_RESEAU_ASSOCIATIONS", ["ID_LIAISON", "ID_RESEAU", "ID_RESEAU_ASSOCIE"]);
}

function apiDefinirAssociationsReseau(idReseau, idsReseauxAssocies) {
  if (!idReseau) throw new Error("Réseau manquant.");
  const sheet = assurerFeuilleReseauAssociations();
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][1] === idReseau) sheet.deleteRow(i + 1);
  }
  (idsReseauxAssocies || []).forEach(idAssocie => {
    if (idAssocie === idReseau) return;
    insererLigneDynamique("DB_RESEAU_ASSOCIATIONS", { ID_LIAISON: genererUUID(), ID_RESEAU: idReseau, ID_RESEAU_ASSOCIE: idAssocie });
  });
  return { success: true };
}

function assurerFeuilleNotesGenerales() {
  return assurerFeuille("DB_NOTES_GENERALES", ["ID_NOTE", "RESEAU_ID", "TYPE", "TEXTE", "DATE_DEBUT", "DATE_FIN", "AUTEUR", "DATE_CREATION"]);
}

function assurerFeuilleDocuments() {
  return assurerFeuille("DB_DOCUMENTS", ["ID_DOCUMENT", "NOM", "URL", "CATEGORIE", "RESEAU_ID", "EQUIPEMENT_ID", "ACTION_ID", "AUTEUR", "DATE_AJOUT"]);
}

// Zones transversales (bâtiment, secteur d'activité...) : indépendantes de l'arborescence
// réseau/topologie, un équipement peut appartenir à plusieurs zones à la fois (ex : un bâtiment
// ET un secteur de production). Sert à cibler un arrêt technique ou une note sur un périmètre
// géographique/organisationnel plutôt que sur un réseau hydraulique.
// Procédures / checklists rattachées à un équipement (ex : la marche à suivre pour isoler un
// château d'eau). Les étapes sont stockées comme du texte, une par ligne — ça reprend tel quel
// la façon dont ces procédures sont déjà rédigées dans les notes existantes, sans forcer une
// ressaisie structurée. L'exécution (case cochée) est éphémère côté client ; seul le fait
// d'avoir suivi la procédure est journalisé, avec la date et l'auteur.
function assurerFeuilleProcedures() {
  const sheet = assurerFeuille("DB_PROCEDURES", ["ID_PROCEDURE", "EQUIPEMENT_ID", "TITRE", "ETAPES", "DATE_CREATION"]);
  // Migration silencieuse : une procédure peut être récurrente (ex : test mensuel de démarrage
  // du groupe électrogène). La fréquence sert uniquement à calculer une échéance prévisionnelle
  // côté client (onglet Suivi > Maintenance prévisionnelle) ; elle ne crée jamais automatiquement
  // une action tant que personne ne l'a validé, pour ne pas polluer les "choses à faire" avec des
  // échéances lointaines.
  const headersClean = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => normaliserHeader(h));
  assurerColonne(sheet, headersClean, "FREQUENCE");
  return sheet;
}

function assurerFeuilleProceduresExecutions() {
  return assurerFeuille("DB_PROCEDURES_EXECUTIONS", ["ID_EXECUTION", "ID_PROCEDURE", "DATE", "AUTEUR"]);
}

// FREQUENCE : "" (ponctuelle, pas de rappel), "HEBDOMADAIRE", "MENSUELLE", "TRIMESTRIELLE",
// "SEMESTRIELLE", "ANNUELLE". Le calcul de la prochaine échéance (dernière exécution + fréquence,
// ou date de création si jamais exécutée) est fait côté client, comme pour le rappel de visite.
function apiAjouterProcedure(equipementId, titre, etapesTexte, frequence) {
  if (!equipementId) throw new Error("Équipement manquant.");
  if (!titre || !titre.trim()) throw new Error("Le titre de la procédure est obligatoire.");
  const etapes = (etapesTexte || "").split("\n").map(l => l.trim()).filter(Boolean);
  if (etapes.length === 0) throw new Error("Ajoute au moins une étape (une par ligne).");
  assurerFeuilleProcedures();
  insererLigneDynamique("DB_PROCEDURES", {
    ID_PROCEDURE: genererUUID(),
    EQUIPEMENT_ID: equipementId,
    TITRE: titre.trim(),
    ETAPES: etapes.join("\n"),
    DATE_CREATION: new Date(),
    FREQUENCE: frequence || ""
  });
  return { success: true };
}

// Modifie une procédure existante en place (titre, étapes, fréquence) sans toucher à son
// historique d'exécutions ni à sa date de création d'origine.
function apiModifierProcedure(idProcedure, titre, etapesTexte, frequence) {
  if (!idProcedure) throw new Error("Procédure manquante.");
  if (!titre || !titre.trim()) throw new Error("Le titre de la procédure est obligatoire.");
  const etapes = (etapesTexte || "").split("\n").map(l => l.trim()).filter(Boolean);
  if (etapes.length === 0) throw new Error("Ajoute au moins une étape (une par ligne).");

  const sheet = assurerFeuilleProcedures();
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => normaliserHeader(h));
  const idxId = headers.indexOf("ID_PROCEDURE");
  const idxTitre = headers.indexOf("TITRE");
  const idxEtapes = headers.indexOf("ETAPES");
  const idxFreq = headers.indexOf("FREQUENCE");

  for (let i = 1; i < data.length; i++) {
    if (data[i][idxId] === idProcedure) {
      if (idxTitre > -1) sheet.getRange(i + 1, idxTitre + 1).setValue(titre.trim());
      if (idxEtapes > -1) sheet.getRange(i + 1, idxEtapes + 1).setValue(etapes.join("\n"));
      if (idxFreq > -1) sheet.getRange(i + 1, idxFreq + 1).setValue(frequence || "");
      return { success: true };
    }
  }
  throw new Error("Procédure introuvable.");
}

function apiSupprimerProcedure(idProcedure) {
  const sheet = assurerFeuilleProcedures();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idProcedure) { sheet.deleteRow(i + 1); break; }
  }
  const sheetExec = assurerFeuilleProceduresExecutions();
  const dataExec = sheetExec.getDataRange().getValues();
  for (let i = dataExec.length - 1; i >= 1; i--) {
    if (dataExec[i][1] === idProcedure) sheetExec.deleteRow(i + 1);
  }
  return { success: true };
}

function apiEnregistrerExecutionProcedure(idProcedure, auteur) {
  if (!idProcedure) throw new Error("Procédure manquante.");
  assurerFeuilleProceduresExecutions();
  insererLigneDynamique("DB_PROCEDURES_EXECUTIONS", {
    ID_EXECUTION: genererUUID(), ID_PROCEDURE: idProcedure, DATE: new Date(), AUTEUR: auteur || "Veolia"
  });
  return { success: true };
}

function assurerFeuilleZones() {
  return assurerFeuille("DB_ZONES", ["ID_ZONE", "NOM", "TYPE", "DESCRIPTION"]);
}

function assurerFeuilleZoneEquipements() {
  return assurerFeuille("DB_ZONE_EQUIPEMENTS", ["ID_LIAISON", "ID_ZONE", "UUID_EQUIPEMENT"]);
}

// Demandes de matériel/fournitures (balisage, EPI, raccords PEHD, outillage, ATEX...) : une
// demande = un en-tête (contexte, statut, demandeur) + plusieurs lignes (désignation, catégorie,
// spec/diamètre, quantité). Rattachable à un réseau/équipement/action, ou libre.
function assurerFeuilleDemandes() {
  return assurerFeuille("DB_DEMANDES_MATERIEL", ["ID_DEMANDE", "TITRE", "RESEAU_ID", "EQUIPEMENT_ID", "ACTION_ID", "STATUT", "DEMANDEUR", "DATE_CREATION"]);
}

function assurerFeuilleDemandesLignes() {
  return assurerFeuille("DB_DEMANDES_LIGNES", ["ID_LIGNE", "ID_DEMANDE", "DESIGNATION", "CATEGORIE", "SPEC", "QUANTITE", "UNITE"]);
}

// Catalogue de nomenclature (repris de la fiche travaux papier CE Dordogne/Limousin) : sert à
// retrouver rapidement une référence connue plutôt que de ressaisir une désignation à chaque
// demande. Amorcé une seule fois à la création de l'onglet ; l'utilisateur peut ensuite corriger
// les codes depuis Configuration si l'OCR/la retranscription initiale comporte des erreurs.
// Catégories/sous-catégories de matériel, éditables depuis Configuration (même principe que les
// réseaux ou les zones) : une ligne PARENT_ID vide = catégorie principale, sinon = sous-catégorie
// rattachée à cette catégorie. Amorcé une seule fois avec un jeu de départ raisonnable.
function assurerFeuilleCategoriesMateriel() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_CATEGORIES_MATERIEL");
  if (sheet) return sheet;
  const nouvelle = assurerFeuille("DB_CATEGORIES_MATERIEL", ["ID_CATEGORIE", "NOM", "PARENT_ID"]);
  const HIERARCHIE_DEPART = {
    "Matériel lourd": ["Aspiratrice", "Pelle mécanique", "Nacelle", "Camion / poids lourd", "Autre matériel lourd"],
    "Petit matériel / Outillage": ["Outillage à main", "Outillage électroportatif", "Pneumatique (outillage)", "Consommables"],
    "Réseau — Tuyauterie": ["PEHD", "PVC", "Fonte", "Autre tuyauterie"],
    "Réseau — Robinetterie": ["Vannes", "Robinets", "Clapets anti-retour", "Ventouses"],
    "Réseau — Raccords & Quincaillerie": ["Colliers de prise", "Brides", "Manchons", "Raccords Septor/Isiflo", "Boulonnerie"],
    "Mesure": ["Débitmètre portable", "Analyse qualité d'eau", "Détection de fuite", "Autre appareil de mesure"],
    "Levage": ["Élingues", "Palan", "Trépied", "Autre levage"],
    "Sécurité / EPI": ["EPI standard", "Travail en hauteur", "ATEX", "CATEC"],
    "Balisage / Signalisation": ["Plots", "Rubalise", "Barrières de chantier", "Panneaux"],
    "Environnement": ["Anti-pollution", "Kit absorbant"],
    "Incendie": ["Extincteurs", "Moyens de lutte"],
    "Pièce sur mesure": ["À faire fabriquer par un prestataire"],
    "Autre": ["Autre"]
  };
  Object.keys(HIERARCHIE_DEPART).forEach(nomCategorie => {
    const idCategorie = genererUUID();
    nouvelle.appendRow([idCategorie, nomCategorie, ""]);
    HIERARCHIE_DEPART[nomCategorie].forEach(nomSousCategorie => {
      nouvelle.appendRow([genererUUID(), nomSousCategorie, idCategorie]);
    });
  });
  return nouvelle;
}

function apiAjouterCategorieMateriel(nom, parentId) {
  if (!nom || !nom.trim()) throw new Error("Le nom est obligatoire.");
  const sheet = assurerFeuilleCategoriesMateriel();
  sheet.appendRow([genererUUID(), nom.trim(), parentId || ""]);
  return { success: true };
}

function apiSupprimerCategorieMateriel(idCategorie) {
  const sheet = assurerFeuilleCategoriesMateriel();
  const data = sheet.getDataRange().getValues();
  // Supprime la catégorie elle-même, et en cascade ses sous-catégories directes si c'était une
  // catégorie principale.
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][0] === idCategorie || data[i][2] === idCategorie) sheet.deleteRow(i + 1);
  }
  return { success: true };
}

function assurerFeuilleCatalogueMateriel() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_CATALOGUE_MATERIEL");
  if (sheet) return sheet;
  const nouvelle = assurerFeuille("DB_CATALOGUE_MATERIEL", ["ID_CATALOGUE", "CODE", "DESIGNATION", "CATEGORIE"]);
  const EAU_POTABLE = [
    ["54", "Collier prise pour PVC"], ["5680", "Robinet prise"], ["5529", "Collier"],
    ["5690", "Robinet double Septor"], ["5769", "B.A.C. carrée"], ["5768", "B.A.C. ronde"],
    ["5775", "Tube allongé télescopique"], ["67537", "Tuyau PEHD 16 bars"], ["3123", "Tuyau Excelle + 16 bars"],
    ["8912", "Filet avertisseur bleu"], ["6148", "Raccord septor femelle"], ["6151", "Raccord septor mâle"],
    ["5710", "Bride ovale"], ["5972", "Robinet Av. Ctr"], ["5878", "Robinet Av. Ctr inviolable"],
    ["6031", "Clapet anti-retour court"], ["68492", "Clapet anti-retour"], ["6741", "Regard PVC"],
    ["6646", "Regard SGB"], ["5150", "Col de cygne"], ["23", "Tuyau"], ["15", "Manchon inox"],
    ["4", "Manchon TGT"], ["4", "Manchon BGT"], ["3", "Bride major stop"], ["41", "SR5"],
    ["01", "B.E."], ["4", "Manchon Gibault"], ["4", "Manchon 3 pièces"], ["", "Compteur"],
    ["63", "Cône fonte"], ["63", "Coude fonte"], ["63", "Té fonte"], ["3", "Robinet vanne"],
    ["0", "Plaque de taraudée"], ["0", "Plaque de réduction"], ["6169", "Coude Isiflo"],
    ["6174", "Té Isiflo"], ["6140", "Jonction court"], ["6143", "Manchon de réparation"],
    ["7", "Réducteur de pression"], ["4591", "Ventouse"]
  ];
  const ASSAINISSEMENT = [
    ["", "Tuyau PVC"], ["", "Coude"], ["", "Filet avertisseur marron"],
    ["8", "Culotte"], ["8430", "Tabouret"], ["8644", "Plaque hydraulique"], ["", "Profondeur"]
  ];
  EAU_POTABLE.forEach(([code, designation]) => {
    nouvelle.appendRow([genererUUID(), code, designation, "Eau potable"]);
  });
  ASSAINISSEMENT.forEach(([code, designation]) => {
    nouvelle.appendRow([genererUUID(), code, designation, "Assainissement"]);
  });
  return nouvelle;
}

function apiObtenirDonneesGlobales() {
  assurerFeuilleReseaux();
  assurerFeuilleReseauAssociations();
  assurerFeuilleNotes();
  assurerFeuilleNotesGenerales();
  assurerFeuilleDocuments();
  assurerFeuilleZones();
  assurerFeuilleZoneEquipements();
  assurerFeuilleDemandes();
  assurerFeuilleDemandesLignes();
  assurerFeuilleCatalogueMateriel();
  assurerFeuilleCategoriesMateriel();
  assurerFeuilleProcedures();
  assurerFeuilleProceduresExecutions();
  // Migration silencieuse : une note générale/arrêt peut désormais cibler une zone en plus (ou à
  // la place) d'un réseau.
  const sheetNotesGen = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_NOTES_GENERALES");
  if (sheetNotesGen) {
    const headersNotesGen = sheetNotesGen.getRange(1, 1, 1, sheetNotesGen.getLastColumn()).getValues()[0].map(h => normaliserHeader(h));
    assurerColonne(sheetNotesGen, headersNotesGen, "ZONE_ID");
  }
  assurerFeuilleActions();
  assurerFeuilleActionsJournal();
  assurerFeuilleIntervenants();
  assurerFeuilleParametres();
  assurerFeuilleHistoriqueStatuts();
  assurerFeuilleBiblioEquipements();
  assurerFeuilleTopologie();
  assurerFeuilleHistoriqueEquipements();
  assurerFeuilleHistoriqueReseauEquipement();
  assurerFeuilleSignalements();
  return {
    reseaux: formaterTableau(safeGetValues("DB_RESEAUX")),
    reseauAssociations: formaterTableau(safeGetValues("DB_RESEAU_ASSOCIATIONS")),
    equipements: formaterTableau(safeGetValues("DB_BIBLIO_EQUIPEMENTS")),
    historiqueEquipements: formaterTableau(safeGetValues("DB_HISTORIQUE_EQUIPEMENTS")),
    historiqueReseauEquipement: formaterTableau(safeGetValues("DB_HISTORIQUE_RESEAU_EQUIPEMENT")),
    signalements: formaterTableau(safeGetValues("DB_SIGNALEMENTS")),
    topologie: formaterTableau(safeGetValues("DB_TOPOLOGIE")),
    // On garde une fenêtre large : le rapport doit pouvoir couvrir plusieurs mois.
    releves: formaterTableau(safeGetValues("DB_HISTORIQUE_RELEVES")).slice(-5000),
    notes: formaterTableau(safeGetValues("DB_NOTES_EQUIPEMENTS")),
    notesGenerales: formaterTableau(safeGetValues("DB_NOTES_GENERALES")),
    documents: formaterTableau(safeGetValues("DB_DOCUMENTS")),
    zones: formaterTableau(safeGetValues("DB_ZONES")),
    zoneEquipements: formaterTableau(safeGetValues("DB_ZONE_EQUIPEMENTS")),
    demandes: formaterTableau(safeGetValues("DB_DEMANDES_MATERIEL")),
    demandesLignes: formaterTableau(safeGetValues("DB_DEMANDES_LIGNES")),
    catalogueMateriel: formaterTableau(safeGetValues("DB_CATALOGUE_MATERIEL")),
    procedures: formaterTableau(safeGetValues("DB_PROCEDURES")),
    proceduresExecutions: formaterTableau(safeGetValues("DB_PROCEDURES_EXECUTIONS")),
    categoriesMateriel: formaterTableau(safeGetValues("DB_CATEGORIES_MATERIEL")),
    actions: formaterTableau(safeGetValues("DB_ACTIONS")),
    journalActions: formaterTableau(safeGetValues("DB_ACTIONS_JOURNAL")),
    intervenants: formaterTableau(safeGetValues("DB_INTERVENANTS")),
    parametres: formaterTableau(safeGetValues("DB_PARAMETRES")),
    historiqueStatuts: formaterTableau(safeGetValues("DB_HISTORIQUE_STATUTS"))
  };
}

/* ==========================================
   DOCUMENTS & ARBORESCENCE GOOGLE DRIVE
   Dossier racine + un sous-dossier par réseau, créés à la demande. Les documents eux-mêmes
   (devis, procédures, plans de prévention...) sont déposés par l'utilisateur dans Drive ; on ne
   fait qu'enregistrer leur lien pour un accès rapide depuis un réseau/équipement/action.
   ========================================== */
const NOM_DOSSIER_RACINE_DRIVE = "WaterFlow Manager - Documents";

function obtenirOuCreerSousDossier(dossierParent, nom) {
  const existants = dossierParent.getFoldersByName(nom);
  return existants.hasNext() ? existants.next() : dossierParent.createFolder(nom);
}

function obtenirDossierRacineDrive() {
  const existants = DriveApp.getFoldersByName(NOM_DOSSIER_RACINE_DRIVE);
  return existants.hasNext() ? existants.next() : DriveApp.createFolder(NOM_DOSSIER_RACINE_DRIVE);
}

// Retourne (en la créant si besoin) l'URL du dossier Drive dédié à un réseau. "Général" sert aux
// documents transverses (devis, procédures) qui ne concernent pas un réseau précis.
function apiObtenirDossierDriveReseau(nomReseau) {
  const racine = obtenirDossierRacineDrive();
  const dossier = obtenirOuCreerSousDossier(racine, nomReseau || "Général");
  return { success: true, url: dossier.getUrl() };
}

function apiAjouterCatalogueMateriel(code, designation, categorie) {
  if (!designation || !designation.trim()) throw new Error("La désignation est obligatoire.");
  const sheet = assurerFeuilleCatalogueMateriel();
  sheet.appendRow([genererUUID(), code || "", designation.trim(), categorie || "Autre"]);
  return { success: true };
}

function apiSupprimerCatalogueMateriel(idCatalogue) {
  const sheet = assurerFeuilleCatalogueMateriel();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idCatalogue) { sheet.deleteRow(i + 1); return { success: true }; }
  }
  return { success: false };
}

// lignes : [{designation, categorie, spec, quantite, unite}, ...]
function apiCreerDemandeMateriel(titre, reseauId, equipementId, actionId, demandeur, lignes) {
  if (!titre || !titre.trim()) throw new Error("Le titre de la demande est obligatoire.");
  if (!lignes || lignes.length === 0) throw new Error("Ajoute au moins une ligne de matériel.");
  assurerFeuilleDemandes();
  assurerFeuilleDemandesLignes();

  const idDemande = genererUUID();
  insererLigneDynamique("DB_DEMANDES_MATERIEL", {
    ID_DEMANDE: idDemande,
    TITRE: titre.trim(),
    RESEAU_ID: reseauId || "",
    EQUIPEMENT_ID: equipementId || "",
    ACTION_ID: actionId || "",
    STATUT: "A_COMMANDER",
    DEMANDEUR: demandeur || "Veolia",
    DATE_CREATION: new Date()
  });
  lignes.forEach(l => {
    if (!l.designation || !l.designation.trim()) return;
    insererLigneDynamique("DB_DEMANDES_LIGNES", {
      ID_LIGNE: genererUUID(), ID_DEMANDE: idDemande,
      DESIGNATION: l.designation.trim(), CATEGORIE: l.categorie || "Autre",
      SPEC: l.spec || "", QUANTITE: l.quantite || 1, UNITE: l.unite || "u"
    });
  });
  return { success: true };
}

function apiAjouterLigneDemande(idDemande, ligne) {
  if (!idDemande || !ligne || !ligne.designation || !ligne.designation.trim()) throw new Error("Désignation manquante.");
  assurerFeuilleDemandesLignes();
  insererLigneDynamique("DB_DEMANDES_LIGNES", {
    ID_LIGNE: genererUUID(), ID_DEMANDE: idDemande,
    DESIGNATION: ligne.designation.trim(), CATEGORIE: ligne.categorie || "Autre",
    SPEC: ligne.spec || "", QUANTITE: ligne.quantite || 1, UNITE: ligne.unite || "u"
  });
  return { success: true };
}

function apiSupprimerLigneDemande(idLigne) {
  const sheet = assurerFeuilleDemandesLignes();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idLigne) { sheet.deleteRow(i + 1); return { success: true }; }
  }
  return { success: false };
}

function apiMettreAJourStatutDemande(idDemande, statut) {
  const sheet = assurerFeuilleDemandes();
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => normaliserHeader(h));
  const idxStatut = headers.indexOf("STATUT");
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idDemande) { sheet.getRange(i + 1, idxStatut + 1).setValue(statut); return { success: true }; }
  }
  return { success: false };
}

function apiSupprimerDemande(idDemande) {
  const sheet = assurerFeuilleDemandes();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idDemande) { sheet.deleteRow(i + 1); break; }
  }
  const sheetLignes = assurerFeuilleDemandesLignes();
  const dataLignes = sheetLignes.getDataRange().getValues();
  for (let i = dataLignes.length - 1; i >= 1; i--) {
    if (dataLignes[i][1] === idDemande) sheetLignes.deleteRow(i + 1);
  }
  return { success: true };
}

function apiAjouterZone(nom, type, description) {
  if (!nom || !nom.trim()) throw new Error("Le nom de la zone est obligatoire.");
  assurerFeuilleZones();
  insererLigneDynamique("DB_ZONES", {
    ID_ZONE: genererUUID(),
    NOM: nom.trim(),
    TYPE: type || "Autre",
    DESCRIPTION: description || ""
  });
  return { success: true };
}

function apiSupprimerZone(idZone) {
  const sheet = assurerFeuilleZones();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idZone) { sheet.deleteRow(i + 1); break; }
  }
  // Nettoie aussi les rattachements équipement ↔ zone devenus orphelins.
  const sheetLiens = assurerFeuilleZoneEquipements();
  const dataLiens = sheetLiens.getDataRange().getValues();
  for (let i = dataLiens.length - 1; i >= 1; i--) {
    if (dataLiens[i][1] === idZone) sheetLiens.deleteRow(i + 1);
  }
  return { success: true };
}

// Remplace intégralement les zones d'un équipement par la liste fournie (plus simple et plus sûr
// qu'un ajout/retrait incrémental depuis l'interface : on supprime ses liens existants puis on
// recrée ceux demandés).
function apiDefinirZonesEquipement(uuidEquipement, idsZones) {
  if (!uuidEquipement) throw new Error("Équipement manquant.");
  const sheet = assurerFeuilleZoneEquipements();
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 1; i--) {
    if (data[i][2] === uuidEquipement) sheet.deleteRow(i + 1);
  }
  (idsZones || []).forEach(idZone => {
    insererLigneDynamique("DB_ZONE_EQUIPEMENTS", { ID_LIAISON: genererUUID(), ID_ZONE: idZone, UUID_EQUIPEMENT: uuidEquipement });
  });
  return { success: true };
}

function apiEnregistrerDocument(nom, url, categorie, reseauId, equipementId, actionId) {
  if (!nom || !nom.trim()) throw new Error("Le nom du document est obligatoire.");
  if (!url || !url.trim()) throw new Error("Le lien Drive est obligatoire.");
  assurerFeuilleDocuments();
  insererLigneDynamique("DB_DOCUMENTS", {
    ID_DOCUMENT: genererUUID(),
    NOM: nom.trim(),
    URL: url.trim(),
    CATEGORIE: categorie || "Autre",
    RESEAU_ID: reseauId || "",
    EQUIPEMENT_ID: equipementId || "",
    ACTION_ID: actionId || "",
    AUTEUR: "Veolia",
    DATE_AJOUT: new Date()
  });
  return { success: true };
}

function apiSupprimerDocument(idDocument) {
  const sheet = assurerFeuilleDocuments();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idDocument) { sheet.deleteRow(i + 1); return { success: true }; }
  }
  return { success: false };
}

function insererLigneDynamique(nomFeuille, objData) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(nomFeuille);
  const headersClean = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => normaliserHeader(h));

  let nouvelleLigne = [];
  for (let i = 0; i < headersClean.length; i++) {
    let cle = headersClean[i];
    let valeurAssociee = "";
    for (let k in objData) {
      if (k.toUpperCase() === cle) { valeurAssociee = objData[k]; break; }
    }
    nouvelleLigne.push(valeurAssociee !== undefined ? valeurAssociee : "");
  }
  sheet.appendRow(nouvelleLigne);
}

function apiCreerReseau(nom, description, domaine) {
  assurerFeuilleReseaux();
  insererLigneDynamique("DB_RESEAUX", { ID_RESEAU: genererUUID(), NOM: nom, DESCRIPTION: description, STATUT: "Actif", DOMAINE: (domaine === "ASSAINISSEMENT") ? "ASSAINISSEMENT" : "EAU_POTABLE" });
  return { success: true };
}

function apiSupprimerReseau(idReseau, pin) {
  if (pin !== CODE_PIN_SECURITE) throw new Error("PIN incorrect.");
  const sheetR = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_RESEAUX");
  const dataR = sheetR.getDataRange().getValues();
  for (let i = 1; i < dataR.length; i++) {
    if (dataR[i][0] === idReseau) { sheetR.deleteRow(i + 1); break; }
  }
  return { success: true };
}

// Permet de modifier le nom, la description et le rattachement (jonction inter-réseaux) d'un
// réseau depuis l'interface web (jusqu'ici seule une édition directe dans le Sheet le permettait).
function apiMettreAJourReseau(idReseau, nom, description, rattacheAUuidEquipement, domaine) {
  if (!idReseau) throw new Error("Réseau manquant.");
  if (!nom || !nom.trim()) throw new Error("Le nom du réseau est obligatoire.");
  if (rattacheAUuidEquipement === idReseau) throw new Error("Un réseau ne peut pas être rattaché à lui-même.");

  const sheet = assurerFeuilleReseaux();
  if (!sheet) throw new Error("Onglet DB_RESEAUX introuvable.");

  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => normaliserHeader(h));
  const idxId = headers.indexOf("ID_RESEAU");
  const idxNom = headers.indexOf("NOM");
  const idxDesc = assurerColonne(sheet, headers, "DESCRIPTION");
  const idxRattache = assurerColonne(sheet, headers, "RATTACHE_A_UUID_EQUIPEMENT");
  const idxDomaine = assurerColonne(sheet, headers, "DOMAINE");

  if (idxId === -1) throw new Error("Colonne ID_RESEAU introuvable.");

  for (let i = 1; i < data.length; i++) {
    if (data[i][idxId] === idReseau) {
      if (idxNom > -1) sheet.getRange(i + 1, idxNom + 1).setValue(nom.trim());
      if (idxDesc > -1) sheet.getRange(i + 1, idxDesc + 1).setValue(description || "");
      if (idxRattache > -1) sheet.getRange(i + 1, idxRattache + 1).setValue(rattacheAUuidEquipement || "");
      if (idxDomaine > -1 && domaine !== undefined) sheet.getRange(i + 1, idxDomaine + 1).setValue(domaine === "ASSAINISSEMENT" ? "ASSAINISSEMENT" : "EAU_POTABLE");
      return { success: true };
    }
  }
  throw new Error("Réseau introuvable.");
}

/* ==========================================
   PARAMÈTRES (clé/valeur) — utilisé pour le seuil d'alerte configurable.
   ========================================== */
function apiEnregistrerParametre(cle, valeur) {
  if (!cle) throw new Error("Paramètre manquant.");
  const sheet = assurerFeuilleParametres();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === cle) { sheet.getRange(i + 1, 2).setValue(valeur); return { success: true }; }
  }
  sheet.appendRow([cle, valeur]);
  return { success: true };
}

// Migration silencieuse de DB_BIBLIO_EQUIPEMENTS :
// - NUMERO_PLAN : repère propre au schéma/plan papier affiché sur site (ex : "C4"). C'est le nom
//   physique de l'équipement sur le terrain ; il ne change pas, même quand le matériel physique
//   est remplacé.
// - NUMERO_SERIE : numéro de série / numéro de compteur gravé sur l'équipement lui-même (utile
//   pour Veolia sur un point de relève AEP par exemple). Il change à chaque remplacement — voir
//   DB_HISTORIQUE_EQUIPEMENTS pour la traçabilité des numéros de série successifs.
function assurerFeuilleBiblioEquipements() {
  // Corrigé : cette fonction se contentait auparavant de LIRE la feuille et de renvoyer null si
  // elle n'existait pas encore, sans jamais la créer — ce qui fonctionnait par accident tant que
  // la feuille DB_BIBLIO_EQUIPEMENTS existait déjà (ancien classeur WaterFlow Manager), mais
  // laissait un classeur tout neuf sans cette table essentielle (équipements/topologie vides en
  // permanence, sans erreur visible). On utilise maintenant le même mécanisme de création
  // automatique que toutes les autres feuilles.
  const sheet = assurerFeuille("DB_BIBLIO_EQUIPEMENTS", ["UUID_EQUIPEMENT", "NOM", "TYPE", "SOUS_TYPE", "UNITE_AUTOMATIQUE", "STATUT", "COORDONNEES_GPS", "NECESSITE_MESURE"]);
  const headersClean = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => normaliserHeader(h));
  assurerColonne(sheet, headersClean, "NUMERO_PLAN");
  assurerColonne(sheet, headersClean, "NUMERO_SERIE");
  return sheet;
}

// Créée si absente — sur un classeur tout neuf (ex : nouvelle déclinaison WaterFlow Signal), cette
// feuille n'existait jamais avant le tout premier ajout d'équipement, ce qui pouvait laisser
// l'arborescence vide silencieusement.
function assurerFeuilleTopologie() {
  return assurerFeuille("DB_TOPOLOGIE", ["ID_LIAISON", "ID_RESEAU", "UUID_PARENT", "UUID_ENFANT"]);
}

// Historique des remplacements de matériel (compteur, capteur, groupe électrogène...) : on garde
// la trace de chaque ancien numéro de série tout en conservant le même UUID_EQUIPEMENT et le même
// NUMERO_PLAN — l'appellation physique locale (ex : "C4") ne bouge jamais, seul le numéro de série
// change et l'historique permet de retrouver quel matériel était en place à quelle période.
function assurerFeuilleHistoriqueEquipements() {
  return assurerFeuille("DB_HISTORIQUE_EQUIPEMENTS", ["ID_HISTORIQUE", "UUID_EQUIPEMENT", "ANCIEN_NUMERO_SERIE", "NOUVEAU_NUMERO_SERIE", "MOTIF", "DATE_REMPLACEMENT", "AUTEUR"]);
}

// Historique des changements de rattachement réseau d'un équipement (ex : une portion de réseau
// qui passait sur l'eau filtrée et qui bascule sur l'eau floculée) : conserve l'ancien et le
// nouveau réseau pour ne pas perdre la traçabilité en cas d'amélioration/refonte du réseau.
function assurerFeuilleHistoriqueReseauEquipement() {
  return assurerFeuille("DB_HISTORIQUE_RESEAU_EQUIPEMENT", ["ID_HISTORIQUE", "UUID_EQUIPEMENT", "ANCIEN_RESEAU_ID", "NOUVEAU_RESEAU_ID", "MOTIF", "DATE_CHANGEMENT", "AUTEUR"]);
}

function apiAjouterEquipementEtLiaison(idReseau, nom, type, sousType, unite, uuidParent, necessiteMesure, numeroPlan, numeroSerie) {
  assurerFeuilleBiblioEquipements();
  const uuidEquipement = genererUUID();
  insererLigneDynamique("DB_BIBLIO_EQUIPEMENTS", { UUID_EQUIPEMENT: uuidEquipement, NOM: nom, TYPE: type, SOUS_TYPE: sousType, UNITE_AUTOMATIQUE: unite, STATUT: "Actif", COORDONNEES_GPS: "", NECESSITE_MESURE: (necessiteMesure === "NON") ? "NON" : "OUI", NUMERO_PLAN: numeroPlan || "", NUMERO_SERIE: numeroSerie || "" });
  insererLigneDynamique("DB_TOPOLOGIE", { ID_LIAISON: genererUUID(), ID_RESEAU: idReseau, UUID_PARENT: uuidParent || "RACINE", UUID_ENFANT: uuidEquipement });
  return { success: true };
}

function apiMettreAJourEquipement(uuid, nouveauNom, coordsGPS, exceptionAnomalie, ordrePriorite, statutService, rappelFrequence, rappelDerniereVisite, necessiteMesure, numeroPlan, numeroSerie) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_BIBLIO_EQUIPEMENTS");
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => normaliserHeader(h));

  let idxNom = headers.indexOf("NOM");
  let idxGPS = headers.findIndex(h => h.includes("GPS"));
  let idxExc = assurerColonne(sheet, headers, "EXCEPTION_ANOMALIE");
  let idxPrio = assurerColonne(sheet, headers, "ORDRE_PRIORITE");
  let idxStatut = assurerColonne(sheet, headers, "STATUT_SERVICE");
  // Rappel de visite périodique (journalier/hebdomadaire/mensuel/annuel), utilisé pour les
  // alertes du dashboard et la vue Calendrier — indépendant du statut de service ci-dessus.
  let idxRappelFreq = assurerColonne(sheet, headers, "RAPPEL_FREQUENCE");
  let idxRappelDerniere = assurerColonne(sheet, headers, "RAPPEL_DERNIERE_VISITE");
  // Distingue les équipements qui ont une vraie mesure à relever de ceux purement structurels
  // (vannes, répartiteurs, filtres à sable...) — sert à les exclure des tournées de saisie
  // générale tout en gardant leur historique/notes accessibles depuis leur fiche.
  let idxNecessiteMesure = assurerColonne(sheet, headers, "NECESSITE_MESURE");
  // Numéro propre au plan/schéma du site (ex : "C4") et numéro de série/compteur gravé sur le
  // matériel — voir apiRemplacerEquipement pour le changement du numéro de série avec historique.
  let idxNumeroPlan = assurerColonne(sheet, headers, "NUMERO_PLAN");
  let idxNumeroSerie = assurerColonne(sheet, headers, "NUMERO_SERIE");

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === uuid) {
      if (idxNom > -1) sheet.getRange(i + 1, idxNom + 1).setValue(nouveauNom);
      if (idxGPS > -1) sheet.getRange(i + 1, idxGPS + 1).setValue(coordsGPS);
      if (idxExc > -1 && exceptionAnomalie !== undefined) sheet.getRange(i + 1, idxExc + 1).setValue(exceptionAnomalie || "NON");
      if (idxPrio > -1 && ordrePriorite !== undefined) sheet.getRange(i + 1, idxPrio + 1).setValue(ordrePriorite || "");
      if (idxRappelFreq > -1 && rappelFrequence !== undefined) sheet.getRange(i + 1, idxRappelFreq + 1).setValue(rappelFrequence || "");
      if (idxRappelDerniere > -1 && rappelDerniereVisite !== undefined) sheet.getRange(i + 1, idxRappelDerniere + 1).setValue(rappelDerniereVisite || "");
      if (idxNecessiteMesure > -1 && necessiteMesure !== undefined) sheet.getRange(i + 1, idxNecessiteMesure + 1).setValue(necessiteMesure || "OUI");
      if (idxNumeroPlan > -1 && numeroPlan !== undefined) sheet.getRange(i + 1, idxNumeroPlan + 1).setValue(numeroPlan || "");
      if (idxNumeroSerie > -1 && numeroSerie !== undefined) sheet.getRange(i + 1, idxNumeroSerie + 1).setValue(numeroSerie || "");
      if (idxStatut > -1 && statutService !== undefined) {
        const ancienStatut = (data[i][idxStatut] || "ACTIF").toString();
        const nouveauStatutFinal = statutService || "ACTIF";
        if (ancienStatut !== nouveauStatutFinal) {
          assurerFeuilleHistoriqueStatuts();
          insererLigneDynamique("DB_HISTORIQUE_STATUTS", {
            ID_ENTREE: genererUUID(),
            UUID_EQUIPEMENT: uuid,
            ANCIEN_STATUT: ancienStatut,
            NOUVEAU_STATUT: nouveauStatutFinal,
            DATE: new Date(),
            AUTEUR: "Veolia"
          });
        }
        sheet.getRange(i + 1, idxStatut + 1).setValue(nouveauStatutFinal);
      }
      return { success: true };
    }
  }
  return { success: false };
}

// Remplacement physique d'un équipement (ex : le compteur C4 de 1990 est changé) : on journalise
// l'ancien numéro de série dans DB_HISTORIQUE_EQUIPEMENTS puis on met à jour le numéro de série
// courant. Le NOM, le NUMERO_PLAN (repère du plan) et l'UUID_EQUIPEMENT ne bougent pas : on garde
// la même appellation physique locale, tout l'historique de relevés/notes/procédures déjà lié à
// cet UUID reste donc intact et continu.
function apiRemplacerEquipement(uuid, nouveauNumeroSerie, motif, dateRemplacement, auteur) {
  if (!uuid) throw new Error("Équipement manquant.");
  if (!nouveauNumeroSerie || !nouveauNumeroSerie.toString().trim()) throw new Error("Le nouveau numéro de série est obligatoire.");

  const sheet = assurerFeuilleBiblioEquipements();
  if (!sheet) throw new Error("Onglet DB_BIBLIO_EQUIPEMENTS introuvable.");
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => normaliserHeader(h));
  const idxId = 0;
  const idxNumeroSerie = headers.indexOf("NUMERO_SERIE");

  for (let i = 1; i < data.length; i++) {
    if (data[i][idxId] === uuid) {
      const ancienNumeroSerie = idxNumeroSerie > -1 ? (data[i][idxNumeroSerie] || "") : "";

      assurerFeuilleHistoriqueEquipements();
      insererLigneDynamique("DB_HISTORIQUE_EQUIPEMENTS", {
        ID_HISTORIQUE: genererUUID(),
        UUID_EQUIPEMENT: uuid,
        ANCIEN_NUMERO_SERIE: ancienNumeroSerie,
        NOUVEAU_NUMERO_SERIE: nouveauNumeroSerie.toString().trim(),
        MOTIF: motif || "",
        DATE_REMPLACEMENT: dateRemplacement ? new Date(dateRemplacement) : new Date(),
        AUTEUR: auteur || "Veolia"
      });

      if (idxNumeroSerie > -1) sheet.getRange(i + 1, idxNumeroSerie + 1).setValue(nouveauNumeroSerie.toString().trim());
      return { success: true };
    }
  }
  throw new Error("Équipement introuvable.");
}

// Récupère récursivement, à l'intérieur d'un même réseau, tous les UUID descendants d'un
// équipement dans DB_TOPOLOGIE (utilisé pour déplacer une branche entière vers un autre réseau
// d'un seul coup, plutôt qu'équipement par équipement).
function obtenirDescendantsDansReseau(uuidRacine, idReseau, dataTopologie) {
  const resultat = [];
  const parId = {};
  dataTopologie.forEach(t => {
    if (t.ID_RESEAU !== idReseau) return;
    if (!parId[t.UUID_PARENT]) parId[t.UUID_PARENT] = [];
    parId[t.UUID_PARENT].push(t.UUID_ENFANT);
  });
  const pile = [uuidRacine];
  while (pile.length > 0) {
    const courant = pile.pop();
    (parId[courant] || []).forEach(enfant => {
      if (resultat.indexOf(enfant) === -1) { resultat.push(enfant); pile.push(enfant); }
    });
  }
  return resultat;
}

// Déplace un équipement (et toute sa branche descendante) d'un réseau vers un autre — utile pour
// une amélioration de réseau (ex : une portion actuellement sur l'eau filtrée qui bascule sur
// l'eau floculée). idLiaison identifie la liaison DB_TOPOLOGIE précise à déplacer (la racine de la
// branche dans son réseau d'origine). nouveauUuidParent est le nouveau point d'accroche dans le
// réseau cible (ou "RACINE"/vide pour accrocher à la racine du réseau cible).
function apiChangerReseauEquipement(idLiaison, nouveauReseauId, nouveauUuidParent, motif, auteur) {
  if (!idLiaison) throw new Error("Liaison manquante.");
  if (!nouveauReseauId) throw new Error("Réseau cible manquant.");

  const sheetTopo = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_TOPOLOGIE");
  if (!sheetTopo) throw new Error("Onglet DB_TOPOLOGIE introuvable.");
  const dataTopo = sheetTopo.getDataRange().getValues();
  const headersTopo = dataTopo[0].map(h => normaliserHeader(h));
  const idxId = headersTopo.indexOf("ID_LIAISON");
  const idxReseau = headersTopo.indexOf("ID_RESEAU");
  const idxParent = headersTopo.indexOf("UUID_PARENT");
  const idxEnfant = headersTopo.indexOf("UUID_ENFANT");

  let ligneRacine = -1, uuidRacine = null, ancienReseauId = null;
  for (let i = 1; i < dataTopo.length; i++) {
    if (dataTopo[i][idxId] === idLiaison) {
      ligneRacine = i;
      uuidRacine = dataTopo[i][idxEnfant];
      ancienReseauId = dataTopo[i][idxReseau];
      break;
    }
  }
  if (ligneRacine === -1) throw new Error("Liaison introuvable.");
  if (ancienReseauId === nouveauReseauId) throw new Error("L'équipement est déjà rattaché à ce réseau.");
  if (nouveauUuidParent === uuidRacine) throw new Error("Un équipement ne peut pas être rattaché à lui-même.");

  const dataTopoObj = formaterTableau(dataTopo);
  const descendants = obtenirDescendantsDansReseau(uuidRacine, ancienReseauId, dataTopoObj);
  const uuidsADeplacer = {};
  uuidsADeplacer[uuidRacine] = true;
  descendants.forEach(u => { uuidsADeplacer[u] = true; });

  // Bascule le réseau de la racine ET de toute sa branche descendante ; seule la racine change de
  // parent (les liaisons internes à la branche restent identiques entre elles).
  for (let i = 1; i < dataTopo.length; i++) {
    if (dataTopo[i][idxReseau] === ancienReseauId && uuidsADeplacer[dataTopo[i][idxEnfant]]) {
      sheetTopo.getRange(i + 1, idxReseau + 1).setValue(nouveauReseauId);
      if (i === ligneRacine) {
        sheetTopo.getRange(i + 1, idxParent + 1).setValue(nouveauUuidParent || "RACINE");
      }
    }
  }

  assurerFeuilleHistoriqueReseauEquipement();
  insererLigneDynamique("DB_HISTORIQUE_RESEAU_EQUIPEMENT", {
    ID_HISTORIQUE: genererUUID(),
    UUID_EQUIPEMENT: uuidRacine,
    ANCIEN_RESEAU_ID: ancienReseauId,
    NOUVEAU_RESEAU_ID: nouveauReseauId,
    MOTIF: motif || "",
    DATE_CHANGEMENT: new Date(),
    AUTEUR: auteur || "Veolia"
  });

  return { success: true, nbDeplaces: 1 + descendants.length };
}

// Permet de fixer l'ordre d'affichage des équipements d'un réseau (Saisie, tournée, rapport,
// arborescence) pour qu'il corresponde à l'ordre physique de la tournée / de la supervision,
// plutôt qu'à l'ordre d'insertion dans la feuille. paires : [[uuid, ordre], ...], en un seul
// aller-retour pour ne pas multiplier les appels lors d'un glisser ▲▼.
function apiDefinirOrdresAffichage(paires) {
  if (!paires || paires.length === 0) return { success: true };
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_BIBLIO_EQUIPEMENTS");
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => normaliserHeader(h));
  const idxOrdre = assurerColonne(sheet, headers, "ORDRE_AFFICHAGE");
  const idxId = 0;

  const parUuid = {};
  paires.forEach(p => { parUuid[p[0]] = p[1]; });

  for (let i = 1; i < data.length; i++) {
    const uuid = data[i][idxId];
    if (Object.prototype.hasOwnProperty.call(parUuid, uuid)) {
      sheet.getRange(i + 1, idxOrdre + 1).setValue(parUuid[uuid]);
    }
  }
  return { success: true };
}

function apiSupprimerLiaison(idLiaison, pin) {
  if (pin !== CODE_PIN_SECURITE) throw new Error("PIN incorrect.");
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_TOPOLOGIE");
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idLiaison) { sheet.deleteRow(i + 1); return { success: true }; }
  }
  return { success: false };
}

// Ajoute une source amont supplémentaire à un équipement existant, sans toucher aux liaisons
// déjà en place. Utilisé pour les collecteurs/répartiteurs qui réunissent plusieurs sources
// (ex : plusieurs pompes qui se rejoignent avant un débitmètre étalon) — le modèle de topologie
// autorisait déjà plusieurs liaisons vers un même UUID_ENFANT, seule l'interface manquait.
function apiAjouterLiaisonSupplementaire(idReseau, uuidParent, uuidEnfant) {
  if (!idReseau || !uuidParent || !uuidEnfant) throw new Error("Paramètres manquants.");
  if (uuidParent === uuidEnfant) throw new Error("Un équipement ne peut pas être sa propre source.");
  insererLigneDynamique("DB_TOPOLOGIE", { ID_LIAISON: genererUUID(), ID_RESEAU: idReseau, UUID_PARENT: uuidParent, UUID_ENFANT: uuidEnfant });
  return { success: true };
}

function apiEnregistrerReleve(uuidEquipement, valeur, operateur, datePersonnalisee) {
  return apiEnregistrerTourneeReleves([{
    uuidEquipement: uuidEquipement, valeur: valeur, operateur: operateur || "Veolia", datePersonnalisee: datePersonnalisee
  }]);
}

// Créée si absente — sur un classeur tout neuf, cette feuille n'existait jamais avant le tout
// premier relevé saisi, ce qui faisait planter la saisie avec "Onglet introuvable" au lieu de
// simplement créer la table.
function assurerFeuilleHistoriqueReleves() {
  return assurerFeuille("DB_HISTORIQUE_RELEVES", ["ID_RELEVE", "HORODATAGE", "UUID_EQUIPEMENT", "VALEUR", "OPERATEUR", "NOM_LISIBLE"]);
}

function apiEnregistrerTourneeReleves(tourneeArray) {
  if (!tourneeArray || tourneeArray.length === 0) return { success: true };

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = assurerFeuilleHistoriqueReleves();

  const dataBib = formaterTableau(safeGetValues("DB_BIBLIO_EQUIPEMENTS"));
  const dataTop = formaterTableau(safeGetValues("DB_TOPOLOGIE"));
  const dataRes = formaterTableau(safeGetValues("DB_RESEAUX"));

  const headersRaw = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const headersClean = headersRaw.map(h => normaliserHeader(h));

  let lignesAAjouter = [];

  tourneeArray.forEach(t => {
    if (t.valeur !== "" && t.valeur !== null && !isNaN(parseFloat(t.valeur))) {
      let nomEq = "Inconnu", idReseau = null, nomReseau = "Réseau Inconnu";

      for(let i=0; i<dataBib.length; i++) if(dataBib[i].UUID_EQUIPEMENT === t.uuidEquipement) nomEq = dataBib[i].NOM;
      for(let i=0; i<dataTop.length; i++) if(dataTop[i].UUID_ENFANT === t.uuidEquipement) idReseau = dataTop[i].ID_RESEAU;
      for(let i=0; i<dataRes.length; i++) if(dataRes[i].ID_RESEAU === idReseau) nomReseau = dataRes[i].NOM;

      let horodatage = t.datePersonnalisee ? new Date(t.datePersonnalisee) : new Date();

      let objData = {
        ID_RELEVE: genererUUID(),
        HORODATAGE: horodatage,
        UUID_EQUIPEMENT: t.uuidEquipement,
        VALEUR: parseFloat(t.valeur),
        OPERATEUR: t.operateur || "Veolia",
        NOM_LISIBLE: `${nomReseau} - ${nomEq}`
      };

      let nouvelleLigne = [];
      for (let i = 0; i < headersClean.length; i++) {
        let cle = headersClean[i];
        let valeurAssociee = "";
        for (let k in objData) {
          if (k.toUpperCase() === cle) { valeurAssociee = objData[k]; break; }
        }
        nouvelleLigne.push(valeurAssociee !== undefined ? valeurAssociee : "");
      }
      lignesAAjouter.push(nouvelleLigne);
    }
  });

  if (lignesAAjouter.length > 0) {
    sheet.getRange(sheet.getLastRow() + 1, 1, lignesAAjouter.length, headersClean.length).setValues(lignesAAjouter);
  }

  // Saisir une mesure pour un équipement équivaut à l'avoir visité : on met à jour son rappel
  // de visite en conséquence, sans attendre un clic manuel séparé sur "Visité aujourd'hui".
  // Ne concerne que les équipements qui ont déjà un rappel configuré (RAPPEL_FREQUENCE non vide).
  const uuidsAvecReleve = tourneeArray
    .filter(t => t.valeur !== "" && t.valeur !== null && !isNaN(parseFloat(t.valeur)))
    .map(t => t.uuidEquipement);
  if (uuidsAvecReleve.length > 0) {
    mettreAJourRappelsVisitePourEquipements(uuidsAvecReleve);
  }

  return { success: true };
}

function mettreAJourRappelsVisitePourEquipements(uuidsEquipements) {
  const sheetBib = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_BIBLIO_EQUIPEMENTS");
  if (!sheetBib) return;
  const data = sheetBib.getDataRange().getValues();
  const headers = data[0].map(h => normaliserHeader(h));
  const idxFreq = headers.indexOf("RAPPEL_FREQUENCE");
  const idxDerniere = headers.indexOf("RAPPEL_DERNIERE_VISITE");
  if (idxFreq === -1 || idxDerniere === -1) return;

  const uuidsSet = {};
  uuidsEquipements.forEach(u => { uuidsSet[u] = true; });
  const aujourdhui = new Date();

  for (let i = 1; i < data.length; i++) {
    if (uuidsSet[data[i][0]] && data[i][idxFreq]) {
      sheetBib.getRange(i + 1, idxDerniere + 1).setValue(aujourdhui);
    }
  }
}

/* ==========================================
   CORRECTION D'UN RELEVÉ MAL SAISI
   ========================================== */

function apiModifierReleve(idReleve, nouvelleValeur, nouvelleDate, nouvelOperateur) {
  if (nouvelleValeur === "" || nouvelleValeur === null || isNaN(parseFloat(nouvelleValeur))) {
    throw new Error("La valeur saisie n'est pas un nombre valide.");
  }

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_HISTORIQUE_RELEVES");
  if (!sheet) throw new Error("Onglet DB_HISTORIQUE_RELEVES introuvable.");

  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => normaliserHeader(h));
  const idxId = headers.indexOf("ID_RELEVE");
  const idxDate = headers.indexOf("HORODATAGE");
  const idxVal = headers.indexOf("VALEUR");
  const idxOp = headers.indexOf("OPERATEUR");

  if (idxId === -1) throw new Error("Colonne ID_RELEVE introuvable dans l'onglet.");

  for (let i = 1; i < data.length; i++) {
    if (data[i][idxId] === idReleve) {
      if (idxVal > -1) sheet.getRange(i + 1, idxVal + 1).setValue(parseFloat(nouvelleValeur));
      if (idxDate > -1 && nouvelleDate) sheet.getRange(i + 1, idxDate + 1).setValue(new Date(nouvelleDate));
      if (idxOp > -1) sheet.getRange(i + 1, idxOp + 1).setValue(nouvelOperateur || "Veolia");
      return { success: true };
    }
  }

  throw new Error("Relevé introuvable (il est peut-être trop ancien pour être modifié depuis cette interface).");
}

function apiSupprimerReleve(idReleve, pin) {
  if (pin !== CODE_PIN_SECURITE) throw new Error("PIN incorrect.");
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_HISTORIQUE_RELEVES");
  if (!sheet) throw new Error("Onglet DB_HISTORIQUE_RELEVES introuvable.");

  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => normaliserHeader(h));
  const idxId = headers.indexOf("ID_RELEVE");
  if (idxId === -1) throw new Error("Colonne ID_RELEVE introuvable dans l'onglet.");

  for (let i = 1; i < data.length; i++) {
    if (data[i][idxId] === idReleve) { sheet.deleteRow(i + 1); return { success: true }; }
  }
  return { success: false };
}

/* ==========================================
   NOTES PAR ÉQUIPEMENT (permanentes / temporaires)
   ========================================== */

function apiAjouterNoteEquipement(uuidEquipement, texte, type, dateExpiration, auteur, photoUrl) {
  if (!uuidEquipement) throw new Error("Équipement manquant.");
  if (!texte || !texte.trim()) throw new Error("Le texte de la note est vide.");
  assurerFeuilleNotes();

  const typeNote = (type === "TEMPORAIRE") ? "TEMPORAIRE" : "PERMANENT";
  insererLigneDynamique("DB_NOTES_EQUIPEMENTS", {
    ID_NOTE: genererUUID(),
    UUID_EQUIPEMENT: uuidEquipement,
    TYPE: typeNote,
    TEXTE: texte.trim(),
    DATE_CREATION: new Date(),
    DATE_EXPIRATION: (typeNote === "TEMPORAIRE" && dateExpiration) ? new Date(dateExpiration) : "",
    AUTEUR: auteur || "Veolia",
    PHOTO_URL: photoUrl || ""
  });
  return { success: true };
}

function apiSupprimerNote(idNote) {
  const sheet = assurerFeuilleNotes();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idNote) { sheet.deleteRow(i + 1); return { success: true }; }
  }
  return { success: false };
}

// Note générale (non liée à un équipement précis) ou arrêt technique, sur un réseau donné
// ou sur "toute l'usine" (reseauId vide). Un arrêt technique nécessite début + fin ; une
// note d'information peut avoir des dates optionnelles (ou aucune = permanente).
function apiAjouterNoteGenerale(reseauId, type, texte, dateDebut, dateFin, auteur, zoneId) {
  if (!texte || !texte.trim()) throw new Error("Le texte de la note est vide.");
  const typeNote = (type === "ARRET") ? "ARRET" : "INFO";
  if (typeNote === "ARRET" && (!dateDebut || !dateFin)) throw new Error("Un arrêt technique nécessite une date de début et de fin.");
  assurerFeuilleNotesGenerales();

  insererLigneDynamique("DB_NOTES_GENERALES", {
    ID_NOTE: genererUUID(),
    RESEAU_ID: reseauId || "",
    ZONE_ID: zoneId || "",
    TYPE: typeNote,
    TEXTE: texte.trim(),
    DATE_DEBUT: dateDebut ? new Date(dateDebut) : "",
    DATE_FIN: dateFin ? new Date(dateFin) : "",
    AUTEUR: auteur || "Veolia",
    DATE_CREATION: new Date()
  });
  return { success: true };
}

function apiSupprimerNoteGenerale(idNote) {
  const sheet = assurerFeuilleNotesGenerales();
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idNote) { sheet.deleteRow(i + 1); return { success: true }; }
  }
  return { success: false };
}

/* ==========================================
   EXPORT PDF — GÉNÉRÉ ENTIÈREMENT CÔTÉ SERVEUR
   Le HTML du rapport est construit ici, à partir des données déjà calculées côté client
   (mêmes calculs que le tableau de bord), puis converti en PDF par les serveurs Google
   (HtmlOutput -> Blob -> getAs('application/pdf')). Aucun rendu de page dans le téléphone
   n'est impliqué : c'est justement ce rendu, dans l'iframe sandboxée d'Apps Script, qui
   plantait systématiquement l'export.
   ========================================== */

function echapperHtml(texte) {
  if (texte === null || texte === undefined) return "";
  return String(texte)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function classeStatutPdf(statut) {
  const s = (statut || "").toLowerCase();
  if (s.indexOf("anomalie") > -1) return "badge-alert";
  if (s.indexOf("attente") > -1 || s.indexOf("seul point") > -1) return "badge-warn";
  if (s.indexOf("sans donnée") > -1 || s.indexOf("inactif") > -1 || s.indexOf("arrêt") > -1) return "badge-idle";
  return "badge-ok";
}

function construireHtmlRapport(d) {
  const style = `
    body { font-family: Helvetica, Arial, sans-serif; color: #1e293b; font-size: 11px; margin: 0; padding: 20px; }
    h1 { color: #1e40af; font-size: 20px; margin: 0 0 4px 0; }
    .meta { color: #64748b; font-size: 10px; margin: 0 0 18px 0; }
    .bloc { margin-bottom: 18px; }
    .titre-bloc { font-size: 11px; font-weight: bold; color: #334155; text-transform: uppercase; border-bottom: 1px solid #cbd5e1; padding-bottom: 4px; margin-bottom: 8px; }
    table { width: 100%; border-collapse: collapse; margin-bottom: 4px; }
    th { background: #334155; color: white; text-align: left; padding: 5px 6px; font-size: 9px; text-transform: uppercase; }
    td { border-bottom: 1px solid #e2e8f0; padding: 5px 6px; font-size: 9px; }
    tr { page-break-inside: avoid; }
    .stats { width: 100%; }
    .stats td { text-align: center; border: 1px solid #e2e8f0; background: #f8fafc; padding: 8px; }
    .stat-val { font-size: 18px; font-weight: bold; color: #1e40af; display: block; }
    .stat-label { font-size: 8px; text-transform: uppercase; color: #64748b; }
    .badge { display: inline-block; padding: 2px 6px; border-radius: 3px; font-size: 8px; font-weight: bold; white-space: nowrap; }
    .badge-ok { background: #d1fae5; color: #065f46; }
    .badge-warn { background: #fef3c7; color: #92400e; }
    .badge-alert { background: #fee2e2; color: #991b1b; }
    .badge-idle { background: #e2e8f0; color: #475569; }
    ul { margin: 0; padding-left: 16px; }
    li { margin-bottom: 3px; }
    .vide { color: #94a3b8; font-style: italic; }
  `;

  const stats = d.stats || {};
  const statsHtml = `
    <table class="stats"><tr>
      <td><span class="stat-val">${echapperHtml(stats.volume)}</span><span class="stat-label">Volume total (m³)</span></td>
      <td><span class="stat-val">${echapperHtml(stats.moyenne)}</span><span class="stat-label">Moyenne (m³/j)</span></td>
      <td><span class="stat-val">${echapperHtml(stats.releves)}</span><span class="stat-label">Relevés</span></td>
      <td><span class="stat-val">${echapperHtml(stats.anomalies)}</span><span class="stat-label">Anomalies</span></td>
    </tr></table>`;

  const syntheseHtml = (d.syntheseRows || []).map(function(r) {
    return `<tr>
      <td>${echapperHtml(r.equipement)}</td><td>${echapperHtml(r.type)}</td>
      <td style="text-align:right">${echapperHtml(r.precedent)}</td><td style="text-align:right">${echapperHtml(r.dernier)}</td>
      <td style="text-align:right">${echapperHtml(r.delta)}</td><td style="text-align:right">${echapperHtml(r.moyenne)}</td>
      <td style="text-align:right">${echapperHtml(r.nbMesures)}</td>
      <td style="text-align:right"><span class="badge ${classeStatutPdf(r.statut)}">${echapperHtml(r.statut)}</span></td>
    </tr>`;
  }).join("");

  const anomaliesHtml = (d.anomalies && d.anomalies.length > 0)
    ? `<ul>${d.anomalies.map(function(a) { return `<li>${echapperHtml(a)}</li>`; }).join("")}</ul>`
    : `<p class="vide">Aucune anomalie détectée sur cette période.</p>`;

  const actionsSuiviHtml = (d.actionsSuivi && d.actionsSuivi.length > 0)
    ? `<div style="margin-top:8px;padding-top:8px;border-top:1px solid #cbd5e1;">
        <p style="font-size:9px;font-weight:bold;color:#64748b;text-transform:uppercase;margin:0 0 4px 0;">Actions de suivi en cours sur ce réseau</p>
        <ul>${d.actionsSuivi.map(function(a) {
          const echeance = a.echeance ? (" — échéance " + echapperHtml(a.echeance)) : "";
          return `<li>${echapperHtml(a.titre)} (${echapperHtml(a.priorite)}, ${echapperHtml(a.statut)}${echeance})</li>`;
        }).join("")}</ul>
      </div>`
    : "";

  const actionsClotureesHtml = (d.actionsCloturees && d.actionsCloturees.length > 0)
    ? `<div style="margin-top:8px;padding-top:8px;border-top:1px solid #cbd5e1;">
        <p style="font-size:9px;font-weight:bold;color:#64748b;text-transform:uppercase;margin:0 0 4px 0;">Incidents traités durant la période</p>
        <ul>${d.actionsCloturees.map(function(a) {
          const resp = a.responsable ? (", par " + echapperHtml(a.responsable)) : "";
          return `<li>${echapperHtml(a.titre)} (${echapperHtml(a.statut)} le ${echapperHtml(a.dateCloture)}${resp})</li>`;
        }).join("")}</ul>
      </div>`
    : "";

  const notesHtml = (d.notes && d.notes.length > 0)
    ? `<ul>${d.notes.map(function(n) { return `<li><b>${echapperHtml(n.equipement)}</b> (${echapperHtml(n.type)}) — ${echapperHtml(n.texte)}</li>`; }).join("")}</ul>`
    : `<p class="vide">Aucune note active sur ce réseau.</p>`;

  const notesGeneralesHtml = (d.notesGenerales && d.notesGenerales.length > 0)
    ? `<div style="margin-top:8px;padding-top:8px;border-top:1px solid #cbd5e1;">
        <p style="font-size:9px;font-weight:bold;color:#64748b;text-transform:uppercase;margin:0 0 4px 0;">Notes générales & arrêts techniques</p>
        <ul>${d.notesGenerales.map(function(n) {
          const label = n.estArret ? ("Arrêt technique (" + echapperHtml(n.dateDebut) + " → " + echapperHtml(n.dateFin) + ")") : "Information";
          return `<li><b>${label}</b> : ${echapperHtml(n.texte)}</li>`;
        }).join("")}</ul>
      </div>`
    : "";

  const journalHtml = (d.journalRows || []).map(function(r) {
    const deltaTxt = r.delta === undefined ? "—" : echapperHtml(r.delta);
    const deltaStyle = (typeof r.delta === "string" && r.delta.indexOf("-") === 0) ? "color:#991b1b;" : "";
    return `<tr>
      <td>${echapperHtml(r.date)}</td><td>${echapperHtml(r.point)}</td>
      <td>${echapperHtml(r.type)}</td><td style="text-align:right">${echapperHtml(r.valeur)}</td>
      <td style="text-align:right;font-weight:bold;${deltaStyle}">${deltaTxt}</td><td>${echapperHtml(r.operateur)}</td>
    </tr>`;
  }).join("");

  // Le graphique (SVG pur, sans dépendance externe) est entièrement construit côté client avec
  // les mêmes données que l'aperçu à l'écran, puis injecté tel quel ici : pas de rendu JS différé
  // à attendre côté serveur (c'est justement ce type de rendu asynchrone, dans l'iframe sandboxée,
  // qui posait problème). Il n'apparaît que si au moins un équipement a été coché dans l'aperçu.
  const blocGraphique = d.graphiqueSvg
    ? `<div class="bloc"><div class="titre-bloc">Graphique d'évolution</div>${d.graphiqueSvg}</div>`
    : "";

  const blocNotesComplementaires = d.notesComplementaires
    ? `<div class="bloc"><div class="titre-bloc">Notes complémentaires</div><p>${echapperHtml(d.notesComplementaires).replace(/\n/g, "<br>")}</p></div>`
    : "";

  return `<!DOCTYPE html><html><head><meta charset="utf-8"><style>${style}</style></head><body>
    <h1>RAPPORT D'EXPLOITATION WATERFLOW</h1>
    <p class="meta">${echapperHtml(d.periodLabel)} — Réseau : <b>${echapperHtml(d.networkName)}</b> — Généré le ${echapperHtml(d.generatedAt)}</p>

    <div class="bloc"><div class="titre-bloc">1. Résumé de la période</div>${statsHtml}</div>

    ${blocGraphique}

    <div class="bloc"><div class="titre-bloc">2. Tableau synthétique par équipement</div>
      <table><thead><tr><th>Équipement</th><th>Type</th><th>Précédent</th><th>Dernier</th><th>Delta</th><th>Moyenne/j</th><th>Nb</th><th>Statut</th></tr></thead>
      <tbody>${syntheseHtml || '<tr><td colspan="8" class="vide">Aucun équipement dans ce réseau.</td></tr>'}</tbody></table>
    </div>

    <div class="bloc"><div class="titre-bloc">3. Anomalies détectées</div>${anomaliesHtml}${actionsSuiviHtml}${actionsClotureesHtml}</div>

    <div class="bloc"><div class="titre-bloc">4. Notes et observations terrain</div>${notesHtml}${notesGeneralesHtml}</div>

    <div class="bloc"><div class="titre-bloc">5. Journal complet des relevés</div>
      <table><thead><tr><th>Horodatage</th><th>Point de mesure</th><th>Type</th><th>Valeur</th><th>Delta</th><th>Opérateur</th></tr></thead>
      <tbody>${journalHtml || '<tr><td colspan="6" class="vide">Aucun relevé dans le journal de cette période.</td></tr>'}</tbody></table>
    </div>

    <div class="bloc"><div class="titre-bloc">6. Conclusion</div><p>${echapperHtml(d.conclusion)}</p></div>

    ${blocNotesComplementaires}
  </body></html>`;
}

function apiGenererRapportPDF(dataRapport, filename) {
  if (!dataRapport) throw new Error("Aucune donnée de rapport reçue.");

  const html = construireHtmlRapport(dataRapport);
  const nomFichier = filename || ("Rapport_" + new Date().getTime() + ".pdf");

  // Conversion HTML -> PDF assurée par les serveurs Google (aucun rendu navigateur).
  const blobHtml = HtmlService.createHtmlOutput(html).getBlob().setName("rapport.html");
  const blobPdf = blobHtml.getAs("application/pdf").setName(nomFichier);

  const nomDossier = "WaterFlow Manager - Rapports";
  const dossiers = DriveApp.getFoldersByName(nomDossier);
  const dossier = dossiers.hasNext() ? dossiers.next() : DriveApp.createFolder(nomDossier);

  const fichier = dossier.createFile(blobPdf);
  fichier.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return { success: true, url: fichier.getUrl(), id: fichier.getId() };
}

function construireHtmlRapportInterventions(d) {
  const aVenirHtml = (d.aVenir && d.aVenir.length > 0)
    ? `<ul>${d.aVenir.map(function(a) {
        const prio = a.priorite ? (" · " + echapperHtml(a.priorite)) : "";
        const resp = a.responsable ? (" · " + echapperHtml(a.responsable)) : "";
        const point = a.dernierPoint ? (`<br><span class="point">Dernier point : ${echapperHtml(a.dernierPoint)}</span>`) : "";
        return `<li><b>${echapperHtml(a.titre)}</b> — ${echapperHtml(a.reseau)} · ${echapperHtml(a.date)}${prio}${resp}${point}</li>`;
      }).join("")}</ul>`
    : `<p class="vide">Aucune action prévue sur cette période pour les réseaux sélectionnés.</p>`;

  const clotureesHtml = (d.cloturees && d.cloturees.length > 0)
    ? `<ul>${d.cloturees.map(function(a) {
        const resp = a.responsable ? (" · " + echapperHtml(a.responsable)) : "";
        const point = a.dernierPoint ? (`<br><span class="point">Dernier point : ${echapperHtml(a.dernierPoint)}</span>`) : "";
        return `<li><b>${echapperHtml(a.titre)}</b> — ${echapperHtml(a.reseau)} · clôturée le ${echapperHtml(a.date)}${resp}${point}</li>`;
      }).join("")}</ul>`
    : `<p class="vide">Aucune action clôturée sur la période précédente pour les réseaux sélectionnés.</p>`;

  const notesGeneralesHtml = (d.notesGenerales && d.notesGenerales.length > 0)
    ? `<ul>${d.notesGenerales.map(function(n) {
        const label = n.estArret ? ("Arrêt technique (" + echapperHtml(n.dateDebut) + " → " + echapperHtml(n.dateFin) + ")") : "Information";
        return `<li><b>${label}</b> — ${echapperHtml(n.reseau)} · ${echapperHtml(n.texte)}</li>`;
      }).join("")}</ul>`
    : `<p class="vide">Aucune note générale ni arrêt technique sur cette fenêtre pour les réseaux sélectionnés.</p>`;

  return `<!DOCTYPE html><html><head><meta charset="utf-8"><style>
    body { font-family: Arial, sans-serif; font-size: 11px; color: #1e293b; padding: 30px; }
    h1 { color: #065f46; font-size: 20px; margin-bottom: 4px; }
    .meta { color: #64748b; font-size: 10px; margin-bottom: 16px; }
    .bloc { margin-bottom: 18px; }
    .titre-bloc { font-size: 11px; font-weight: bold; text-transform: uppercase; border-bottom: 1px solid #cbd5e1; padding-bottom: 4px; margin-bottom: 6px; }
    ul { margin: 0; padding-left: 18px; }
    li { margin-bottom: 6px; }
    .point { color: #64748b; font-style: italic; }
    .vide { color: #94a3b8; font-style: italic; }
  </style></head><body>
    <h1>RAPPORT D'INTERVENTIONS</h1>
    <div class="meta">${echapperHtml(d.periodeLabel || "")}<br>Réseaux inclus : ${echapperHtml(d.reseauxLabel || "")}<br>Généré le ${new Date().toLocaleString("fr-FR")}</div>
    <div class="bloc"><div class="titre-bloc">À venir sur la période</div>${aVenirHtml}</div>
    <div class="bloc"><div class="titre-bloc">Clôturées sur la période précédente</div>${clotureesHtml}</div>
    <div class="bloc"><div class="titre-bloc">Notes générales & arrêts techniques</div>${notesGeneralesHtml}</div>
  </body></html>`;
}

function apiGenererRapportInterventionsPDF(dataRapport, filename) {
  if (!dataRapport) throw new Error("Aucune donnée de rapport reçue.");

  const html = construireHtmlRapportInterventions(dataRapport);
  const nomFichier = filename || ("Rapport_Interventions_" + new Date().getTime() + ".pdf");

  const blobHtml = HtmlService.createHtmlOutput(html).getBlob().setName("rapport.html");
  const blobPdf = blobHtml.getAs("application/pdf").setName(nomFichier);

  const nomDossier = "WaterFlow Manager - Rapports";
  const dossiers = DriveApp.getFoldersByName(nomDossier);
  const dossier = dossiers.hasNext() ? dossiers.next() : DriveApp.createFolder(nomDossier);

  const fichier = dossier.createFile(blobPdf);
  fichier.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

  return { success: true, url: fichier.getUrl(), id: fichier.getId() };
}

/* ==========================================
   SUIVI DES ACTIONS (to-do / interventions)
   Lot 1 : création, filtres, journal d'historique append-only.
   Les dépendances entre actions, fiches automates et chronologie globale
   sont volontairement laissées pour un lot suivant.
   ========================================== */

function apiCreerAction(titre, idReseau, responsable, priorite, datePrevue, categorie, idEquipement, actionParentId, localisationLibre, coordsGPS, declarantOrigine) {
  if (!titre || !titre.trim()) throw new Error("Le titre de l'action est obligatoire.");
  assurerFeuilleActions();
  assurerFeuilleActionsJournal();

  const idAction = genererUUID();
  const maintenant = new Date();

  insererLigneDynamique("DB_ACTIONS", {
    ID_ACTION: idAction,
    TITRE: titre.trim(),
    CATEGORIE: categorie || "",
    RESEAU_ID: idReseau || "",
    EQUIPEMENT_ID: idEquipement || "",
    ACTION_PARENT_ID: actionParentId || "",
    RESPONSABLE: responsable || "Non assigné",
    PRIORITE: priorite || "NORMALE",
    STATUT: "A_FAIRE",
    DATE_CREATION: maintenant,
    DATE_PREVUE: datePrevue ? new Date(datePrevue) : "",
    DATE_CLOTURE: "",
    AUTEUR: "Veolia",
    LOCALISATION_LIBRE: localisationLibre || "",
    COORDONNEES_GPS: coordsGPS || "",
    DECLARANT_ORIGINE: declarantOrigine || ""
  });

  insererLigneDynamique("DB_ACTIONS_JOURNAL", {
    ID_ENTREE: genererUUID(),
    ID_ACTION: idAction,
    DATE: maintenant,
    AUTEUR: "Veolia",
    TYPE: "Création",
    TEXTE: "Action créée."
  });

  return { success: true, idAction: idAction };
}

/* ==========================================
   SIGNALEMENTS (WaterFlow Signal)
   ------------------------------------------------------------------
   Porte d'entrée volontairement "sans expertise réseau requise" : n'importe qui repérant quelque
   chose d'anormal sur le terrain (résurgence suspecte, trop-plein, odeur, flaque inexpliquée...)
   peut le consigner en indiquant au mieux — et de façon facultative — sur quel réseau/équipement
   ça pourrait se rapporter. Le rattachement précis et définitif se fait au moment du triage, par
   quelqu'un qui connaît la topologie, via apiConvertirSignalementEnAction — qui réutilise
   exactement le système d'Actions/Suivi existant (aucune nouvelle mécanique de suivi créée).
   ========================================== */

function apiEnvoyerSignalement(declarant, description, localisationLibre, coordsGPS, domaine, idReseauSuggere, idEquipementSuggere, urgence) {
  if (!description || !description.trim()) throw new Error("Merci de décrire ce qui a été constaté.");
  assurerFeuilleSignalements();
  const urgenceFinale = ["BASSE", "NORMALE", "HAUTE"].indexOf(urgence) > -1 ? urgence : "NORMALE";
  insererLigneDynamique("DB_SIGNALEMENTS", {
    ID_SIGNALEMENT: genererUUID(),
    DATE_SIGNALEMENT: new Date(),
    DECLARANT: (declarant || "").trim(),
    DESCRIPTION: description.trim(),
    LOCALISATION_LIBRE: (localisationLibre || "").trim(),
    COORDONNEES_GPS: (coordsGPS || "").trim(),
    DOMAINE: (domaine === "ASSAINISSEMENT") ? "ASSAINISSEMENT" : "EAU_POTABLE",
    RESEAU_ID_SUGGERE: idReseauSuggere || "",
    EQUIPEMENT_ID_SUGGERE: idEquipementSuggere || "",
    URGENCE: urgenceFinale,
    STATUT: "NOUVEAU",
    ID_ACTION_LIEE: "",
    DATE_TRAITEMENT: "",
    TRAITE_PAR: "",
    MOTIF_REJET: ""
  });
  return { success: true };
}

function apiPrendreEnChargeSignalement(idSignalement, traitePar) {
  const sheet = assurerFeuilleSignalements();
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => normaliserHeader(h));
  const idxStatut = headers.indexOf("STATUT");
  const idxTraitePar = headers.indexOf("TRAITE_PAR");
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idSignalement) {
      sheet.getRange(i + 1, idxStatut + 1).setValue("EN_ANALYSE");
      sheet.getRange(i + 1, idxTraitePar + 1).setValue(traitePar || "");
      return { success: true };
    }
  }
  throw new Error("Signalement introuvable.");
}

function apiRejeterSignalement(idSignalement, motif, traitePar) {
  if (!motif || !motif.trim()) throw new Error("Le motif de rejet est obligatoire.");
  const sheet = assurerFeuilleSignalements();
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => normaliserHeader(h));
  const idx = {};
  ["STATUT", "DATE_TRAITEMENT", "TRAITE_PAR", "MOTIF_REJET"].forEach(c => idx[c] = headers.indexOf(c));
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idSignalement) {
      sheet.getRange(i + 1, idx.STATUT + 1).setValue("REJETE");
      sheet.getRange(i + 1, idx.DATE_TRAITEMENT + 1).setValue(new Date());
      sheet.getRange(i + 1, idx.TRAITE_PAR + 1).setValue(traitePar || "");
      sheet.getRange(i + 1, idx.MOTIF_REJET + 1).setValue(motif.trim());
      return { success: true };
    }
  }
  throw new Error("Signalement introuvable.");
}

// Convertit un signalement en Action de suivi (réutilise apiCreerAction) : c'est ici que le
// rattachement définitif à un réseau — et, si besoin, un équipement précis — est fait. Le
// signalement garde la trace de l'action créée (ID_ACTION_LIEE) et l'action garde la trace
// inverse (ID_SIGNALEMENT_ORIGINE, ajoutée sur DB_ACTIONS) pour remonter à la demande d'origine.
function apiConvertirSignalementEnAction(idSignalement, titre, idReseau, idEquipement, responsable, priorite, datePrevue, categorie, actionParentId, traitePar, localisationOverride, coordsGPSOverride) {
  if (!idSignalement) throw new Error("Signalement manquant.");
  if (!idReseau) throw new Error("Le réseau est obligatoire pour convertir un signalement en action.");

  // On lit d'abord le signalement pour récupérer localisation/GPS/déclarant — sans ça, ces
  // informations saisies par le déclarant seraient perdues au passage en Suivi, alors qu'elles
  // sont souvent essentielles pour que le technicien sache où se rendre sur le terrain. Si la
  // personne qui traite le signalement a ajusté la localisation/le point GPS dans le formulaire
  // de conversion (ex : repositionné le repère sur la carte plus précisément), cette valeur
  // corrigée prime sur celle d'origine du signalement.
  const sheetSignal = assurerFeuilleSignalements();
  const dataSignal = sheetSignal.getDataRange().getValues();
  const headersSignal = dataSignal[0].map(h => normaliserHeader(h));
  const idxSignal = {};
  ["STATUT", "ID_ACTION_LIEE", "DATE_TRAITEMENT", "TRAITE_PAR", "LOCALISATION_LIBRE", "COORDONNEES_GPS", "DECLARANT"].forEach(c => idxSignal[c] = headersSignal.indexOf(c));

  let ligneSignalement = -1, localisationLibre = "", coordsGPS = "", declarant = "";
  for (let i = 1; i < dataSignal.length; i++) {
    if (dataSignal[i][0] === idSignalement) {
      ligneSignalement = i;
      localisationLibre = idxSignal.LOCALISATION_LIBRE > -1 ? (dataSignal[i][idxSignal.LOCALISATION_LIBRE] || "") : "";
      coordsGPS = idxSignal.COORDONNEES_GPS > -1 ? (dataSignal[i][idxSignal.COORDONNEES_GPS] || "") : "";
      declarant = idxSignal.DECLARANT > -1 ? (dataSignal[i][idxSignal.DECLARANT] || "") : "";
      break;
    }
  }
  if (ligneSignalement === -1) throw new Error("Signalement introuvable.");

  if (localisationOverride !== undefined && localisationOverride !== null) localisationLibre = localisationOverride;
  if (coordsGPSOverride !== undefined && coordsGPSOverride !== null) coordsGPS = coordsGPSOverride;

  const resultatAction = apiCreerAction(titre, idReseau, responsable, priorite, datePrevue, categorie, idEquipement, actionParentId, localisationLibre, coordsGPS, declarant);
  const idAction = resultatAction.idAction;

  // Trace l'origine sur l'action nouvellement créée.
  const sheetActions = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_ACTIONS");
  const dataActions = sheetActions.getDataRange().getValues();
  const headersActions = dataActions[0].map(h => normaliserHeader(h));
  const idxOrigine = headersActions.indexOf("ID_SIGNALEMENT_ORIGINE");
  for (let i = 1; i < dataActions.length; i++) {
    if (dataActions[i][0] === idAction) { sheetActions.getRange(i + 1, idxOrigine + 1).setValue(idSignalement); break; }
  }

  sheetSignal.getRange(ligneSignalement + 1, idxSignal.STATUT + 1).setValue("CONVERTI");
  sheetSignal.getRange(ligneSignalement + 1, idxSignal.ID_ACTION_LIEE + 1).setValue(idAction);
  sheetSignal.getRange(ligneSignalement + 1, idxSignal.DATE_TRAITEMENT + 1).setValue(new Date());
  sheetSignal.getRange(ligneSignalement + 1, idxSignal.TRAITE_PAR + 1).setValue(traitePar || "");

  return { success: true, idAction: idAction };
}

// Une action n'est jamais réécrite : chaque commentaire ou modification (statut, priorité,
// responsable, échéance) ajoute une ligne au journal. DATE_CLOTURE est renseignée si le
// nouveau statut est "TERMINEE" ou "ANNULEE".
function apiAjouterEntreeJournalAction(idAction, texte, nouveauStatut, nouvellePriorite, nouveauResponsable, nouvelleDatePrevue, photoUrl, nouveauReseau, nouvelEquipement, nouveauTitre, nouvelleActionParente) {
  if (!idAction) throw new Error("Action manquante.");
  const aUnChangement = !!(nouveauStatut || nouvellePriorite || nouveauResponsable || nouvelleDatePrevue || nouveauReseau || nouvelEquipement || nouveauTitre || nouvelleActionParente);
  if ((!texte || !texte.trim()) && !aUnChangement && !photoUrl) throw new Error("Merci de saisir un commentaire ou de modifier au moins un champ.");

  assurerFeuilleActionsJournal();
  const maintenant = new Date();
  const auteur = "Veolia";

  if (aUnChangement) {
    const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_ACTIONS");
    const data = sheet.getDataRange().getValues();
    const headers = data[0].map(h => normaliserHeader(h));
    const idxId = headers.indexOf("ID_ACTION");
    const idxTitre = headers.indexOf("TITRE");
    const idxStatut = headers.indexOf("STATUT");
    const idxCloture = headers.indexOf("DATE_CLOTURE");
    const idxPriorite = headers.indexOf("PRIORITE");
    const idxResponsable = headers.indexOf("RESPONSABLE");
    const idxDatePrevue = headers.indexOf("DATE_PREVUE");
    const idxReseau = headers.indexOf("RESEAU_ID");
    const idxEquipement = headers.indexOf("EQUIPEMENT_ID");
    const idxActionParente = headers.indexOf("ACTION_PARENT_ID");

    for (let i = 1; i < data.length; i++) {
      if (data[i][idxId] === idAction) {
        if (nouveauTitre && nouveauTitre.trim() && idxTitre > -1) sheet.getRange(i + 1, idxTitre + 1).setValue(nouveauTitre.trim());
        if (nouveauStatut && idxStatut > -1) {
          sheet.getRange(i + 1, idxStatut + 1).setValue(nouveauStatut);
          if (idxCloture > -1) {
            const estCloturee = (nouveauStatut === "TERMINEE" || nouveauStatut === "ANNULEE");
            sheet.getRange(i + 1, idxCloture + 1).setValue(estCloturee ? maintenant : "");
          }
        }
        if (nouvellePriorite && idxPriorite > -1) sheet.getRange(i + 1, idxPriorite + 1).setValue(nouvellePriorite);
        if (nouveauResponsable && idxResponsable > -1) sheet.getRange(i + 1, idxResponsable + 1).setValue(nouveauResponsable);
        if (nouvelleDatePrevue && idxDatePrevue > -1) sheet.getRange(i + 1, idxDatePrevue + 1).setValue(new Date(nouvelleDatePrevue));
        // "__AUCUN__" détache explicitement le réseau/équipement/action parente (ex : une fuite
        // d'abord non attribuée, puis identifiée sur un réseau précis, ou l'inverse pour corriger).
        if (nouveauReseau && idxReseau > -1) sheet.getRange(i + 1, idxReseau + 1).setValue(nouveauReseau === "__AUCUN__" ? "" : nouveauReseau);
        if (nouvelEquipement && idxEquipement > -1) sheet.getRange(i + 1, idxEquipement + 1).setValue(nouvelEquipement === "__AUCUN__" ? "" : nouvelEquipement);
        if (nouvelleActionParente && idxActionParente > -1) sheet.getRange(i + 1, idxActionParente + 1).setValue(nouvelleActionParente === "__AUCUN__" ? "" : nouvelleActionParente);
        break;
      }
    }

    insererLigneDynamique("DB_ACTIONS_JOURNAL", {
      ID_ENTREE: genererUUID(), ID_ACTION: idAction, DATE: maintenant, AUTEUR: auteur,
      TYPE: "Mise à jour",
      TEXTE: texte && texte.trim() ? texte.trim() : "Action mise à jour.",
      PHOTO_URL: photoUrl || ""
    });
  } else {
    insererLigneDynamique("DB_ACTIONS_JOURNAL", {
      ID_ENTREE: genererUUID(), ID_ACTION: idAction, DATE: maintenant, AUTEUR: auteur,
      TYPE: "Commentaire", TEXTE: texte ? texte.trim() : "",
      PHOTO_URL: photoUrl || ""
    });
  }

  return { success: true };
}

function apiSupprimerAction(idAction, pin) {
  if (pin !== CODE_PIN_SECURITE) throw new Error("PIN incorrect.");
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_ACTIONS");
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idAction) { sheet.deleteRow(i + 1); return { success: true }; }
  }
  return { success: false };
}

/* ==========================================
   INTERVENANTS RÉCURRENTS (Veolia, Eurenco, prestataires...)
   Permet de choisir dans une liste préenregistrée au lieu de retaper
   ou d'effacer un champ pré-rempli à chaque saisie.
   ========================================== */

function apiAjouterIntervenant(nom, email, telephone) {
  if (!nom || !nom.trim()) throw new Error("Le nom est obligatoire.");
  assurerFeuilleIntervenants();

  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_INTERVENANTS");
  const data = sheet.getDataRange().getValues();
  const nomPropre = nom.trim();
  for (let i = 1; i < data.length; i++) {
    if ((data[i][1] || "").toString().toLowerCase() === nomPropre.toLowerCase()) {
      throw new Error("Cet intervenant existe déjà.");
    }
  }

  insererLigneDynamique("DB_INTERVENANTS", { ID_INTERVENANT: genererUUID(), NOM: nomPropre, EMAIL: email || "", TELEPHONE: telephone || "" });
  return { success: true };
}

function apiModifierIntervenant(idIntervenant, nom, email, telephone) {
  if (!nom || !nom.trim()) throw new Error("Le nom est obligatoire.");
  const sheet = assurerFeuilleIntervenants();
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => normaliserHeader(h));
  const idxNom = headers.indexOf("NOM");
  const idxEmail = headers.indexOf("EMAIL");
  const idxTel = headers.indexOf("TELEPHONE");
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idIntervenant) {
      if (idxNom > -1) sheet.getRange(i + 1, idxNom + 1).setValue(nom.trim());
      if (idxEmail > -1) sheet.getRange(i + 1, idxEmail + 1).setValue(email || "");
      if (idxTel > -1) sheet.getRange(i + 1, idxTel + 1).setValue(telephone || "");
      return { success: true };
    }
  }
  throw new Error("Intervenant introuvable.");
}

function apiSupprimerIntervenant(idIntervenant) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("DB_INTERVENANTS");
  if (!sheet) return { success: false };
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === idIntervenant) { sheet.deleteRow(i + 1); return { success: true }; }
  }
  return { success: false };
}
