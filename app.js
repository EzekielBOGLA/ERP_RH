/* ==========================================================================
   BETON CONSULT TOGO — ERP RH • PAIE • CONTRATS (V9) — logiciel web autonome
   Étape 1 : en-tête, navigation 46 onglets, ACCUEIL, session par CodeHash,
   MODULE 01 • PARAMÉTRAGE (8 feuilles éditables), import / export Excel.
   Étape 2 : MODULE 02 • RESSOURCES HUMAINES (7 feuilles) et MODULE 03 • ACTIVITÉ (5 feuilles).
   JavaScript Vanilla (ES6+), aucune dépendance hors Chart.js et SheetJS.
   ========================================================================== */
'use strict';

/* ==========================================================================
   SECTION 0 — DONNÉES D'AMORÇAGE (extraites à l'identique du classeur V9)
   ========================================================================== */
const SEED = {
  "roles": [
    {
      "nom": "Administrateur",
      "perimetre": "Gère les comptes, les rôles et les droits ; accès complet à toutes les feuilles."
    },
    {
      "nom": "Direction générale",
      "perimetre": "Pilotage stratégique : tableaux de bord, états, Administration générale ; approuve la paie."
    },
    {
      "nom": "Ressources humaines",
      "perimetre": "Dossiers du personnel, contrats, congés, catalogue des postes ; lecture de la paie."
    },
    {
      "nom": "Gestionnaire de paie",
      "perimetre": "Saisie des éléments variables, calcul et contrôle de la paie ; états sociaux et bancaires."
    },
    {
      "nom": "Finance",
      "perimetre": "États financiers et comptables, analytique projet, simulation budgétaire ; pas d'accès aux dossiers RH."
    },
    {
      "nom": "Chef de projet",
      "perimetre": "Suivi de ses projets : présences, missions, heures supplémentaires ; lecture de l'analytique."
    },
    {
      "nom": "Consultation",
      "perimetre": "Lecture des tableaux de bord de synthèse uniquement."
    }
  ],
  "sheets": [
    {
      "nom": "PARAMETRES",
      "intitule": "Paramètres généraux",
      "rubrique": "Paramétrage"
    },
    {
      "nom": "RUBRIQUES_PAIE",
      "intitule": "Rubriques de paie",
      "rubrique": "Paramétrage"
    },
    {
      "nom": "BAREMES",
      "intitule": "Barèmes",
      "rubrique": "Paramétrage"
    },
    {
      "nom": "ASSIETTES",
      "intitule": "Assiettes de cotisation",
      "rubrique": "Paramétrage"
    },
    {
      "nom": "PARAMETRES_CONVENTION",
      "intitule": "Conventions",
      "rubrique": "Paramétrage"
    },
    {
      "nom": "BAREME_IRPP",
      "intitule": "Barème IRPP annuel",
      "rubrique": "Paramétrage"
    },
    {
      "nom": "REGIMES_PERSONNEL",
      "intitule": "Régimes des travailleurs",
      "rubrique": "Paramétrage"
    },
    {
      "nom": "LISTES_REFERENCE",
      "intitule": "Listes de référence",
      "rubrique": "Paramétrage"
    },
    {
      "nom": "EMPLOYES",
      "intitule": "Dossiers du personnel",
      "rubrique": "Ressources Humaines"
    },
    {
      "nom": "REFERENTIEL_PERSONNEL",
      "intitule": "Référentiel personnel",
      "rubrique": "Ressources Humaines"
    },
    {
      "nom": "SERVICES",
      "intitule": "Services",
      "rubrique": "Ressources Humaines"
    },
    {
      "nom": "FONCTIONS",
      "intitule": "Catalogue des postes",
      "rubrique": "Ressources Humaines"
    },
    {
      "nom": "HIERARCHIE",
      "intitule": "Hiérarchie",
      "rubrique": "Ressources Humaines"
    },
    {
      "nom": "CONTRATS",
      "intitule": "Contrats",
      "rubrique": "Ressources Humaines"
    },
    {
      "nom": "CONGES",
      "intitule": "Congés",
      "rubrique": "Ressources Humaines"
    },
    {
      "nom": "PROJETS",
      "intitule": "Projets",
      "rubrique": "Activité"
    },
    {
      "nom": "CENTRES_COUTS",
      "intitule": "Centres de coûts",
      "rubrique": "Activité"
    },
    {
      "nom": "PRESENCES",
      "intitule": "Présences",
      "rubrique": "Activité"
    },
    {
      "nom": "MISSIONS",
      "intitule": "Missions",
      "rubrique": "Activité"
    },
    {
      "nom": "HEURES_SUP",
      "intitule": "Heures supplémentaires",
      "rubrique": "Activité"
    },
    {
      "nom": "PERIODE_PAIE",
      "intitule": "Période et clôture du mois",
      "rubrique": "Rémunération"
    },
    {
      "nom": "PRIMES",
      "intitule": "Primes",
      "rubrique": "Rémunération"
    },
    {
      "nom": "AVANCES",
      "intitule": "Avances",
      "rubrique": "Rémunération"
    },
    {
      "nom": "PRETS",
      "intitule": "Prêts",
      "rubrique": "Rémunération"
    },
    {
      "nom": "MOUVEMENTS_PAIE",
      "intitule": "Mouvements de paie",
      "rubrique": "Rémunération"
    },
    {
      "nom": "PAIE_ENTETE",
      "intitule": "En-tête de paie",
      "rubrique": "Rémunération"
    },
    {
      "nom": "CALCUL_PAIE",
      "intitule": "Calcul de la paie",
      "rubrique": "Rémunération"
    },
    {
      "nom": "BULLETIN",
      "intitule": "Bulletin de paie",
      "rubrique": "Rémunération"
    },
    {
      "nom": "SIMULATION_12M",
      "intitule": "Simulation et comparaisons",
      "rubrique": "Rémunération"
    },
    {
      "nom": "HISTORIQUE_PAIE",
      "intitule": "Historique mensuel",
      "rubrique": "Rémunération"
    },
    {
      "nom": "VALIDATIONS_PAIE",
      "intitule": "Validations de la paie",
      "rubrique": "Rémunération"
    },
    {
      "nom": "ETAT_BANCAIRE",
      "intitule": "État bancaire",
      "rubrique": "Sorties & États"
    },
    {
      "nom": "ETAT_CNSS",
      "intitule": "État CNSS / AMU",
      "rubrique": "Sorties & États"
    },
    {
      "nom": "ETAT_FISCAL",
      "intitule": "État fiscal",
      "rubrique": "Sorties & États"
    },
    {
      "nom": "ECRITURES_COMPTABLES",
      "intitule": "Écritures comptables",
      "rubrique": "Sorties & États"
    },
    {
      "nom": "VENTILATION_ANALYTIQUE",
      "intitule": "Ventilation analytique",
      "rubrique": "Sorties & États"
    },
    {
      "nom": "ADMINISTRATION_GENERALE",
      "intitule": "Administration générale",
      "rubrique": "Pilotage & Contrôle"
    },
    {
      "nom": "DASHBOARD_RH",
      "intitule": "Tableau de bord RH",
      "rubrique": "Pilotage & Contrôle"
    },
    {
      "nom": "DASHBOARD_FINANCE",
      "intitule": "Tableau de bord Finance",
      "rubrique": "Pilotage & Contrôle"
    },
    {
      "nom": "DASHBOARD_PROJET",
      "intitule": "Tableau de bord Projets",
      "rubrique": "Pilotage & Contrôle"
    },
    {
      "nom": "ALERTES",
      "intitule": "Alertes",
      "rubrique": "Pilotage & Contrôle"
    },
    {
      "nom": "AUDIT_LOG",
      "intitule": "Journal d'audit",
      "rubrique": "Pilotage & Contrôle"
    },
    {
      "nom": "UTILISATEURS",
      "intitule": "Utilisateurs et accès",
      "rubrique": "Pilotage & Contrôle"
    },
    {
      "nom": "ADMIN_ACCES",
      "intitule": "Administration des accès",
      "rubrique": "Pilotage & Contrôle"
    },
    {
      "nom": "GUIDE_UTILISATION",
      "intitule": "Guide d'utilisation",
      "rubrique": "Pilotage & Contrôle"
    }
  ],
  "matrix": {
    "PARAMETRES": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Aucun", "Aucun"],
    "RUBRIQUES_PAIE": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Aucun", "Aucun"],
    "BAREMES": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Aucun", "Aucun"],
    "ASSIETTES": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Aucun", "Aucun"],
    "PARAMETRES_CONVENTION": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Aucun", "Aucun"],
    "BAREME_IRPP": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Aucun", "Aucun"],
    "REGIMES_PERSONNEL": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Aucun", "Aucun"],
    "LISTES_REFERENCE": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Aucun", "Aucun"],
    "EMPLOYES": ["Admin", "Lecture", "Saisie", "Lecture", "Aucun", "Aucun", "Aucun"],
    "REFERENTIEL_PERSONNEL": ["Admin", "Lecture", "Saisie", "Aucun", "Aucun", "Aucun", "Aucun"],
    "SERVICES": ["Admin", "Lecture", "Saisie", "Lecture", "Aucun", "Aucun", "Aucun"],
    "FONCTIONS": ["Admin", "Lecture", "Saisie", "Lecture", "Aucun", "Aucun", "Aucun"],
    "HIERARCHIE": ["Admin", "Lecture", "Saisie", "Aucun", "Aucun", "Aucun", "Aucun"],
    "CONTRATS": ["Admin", "Lecture", "Saisie", "Lecture", "Aucun", "Aucun", "Aucun"],
    "CONGES": ["Admin", "Lecture", "Saisie", "Lecture", "Aucun", "Aucun", "Aucun"],
    "PROJETS": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Lecture", "Aucun"],
    "CENTRES_COUTS": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Lecture", "Aucun"],
    "PRESENCES": ["Admin", "Lecture", "Saisie", "Saisie", "Aucun", "Saisie", "Aucun"],
    "MISSIONS": ["Admin", "Lecture", "Lecture", "Saisie", "Aucun", "Saisie", "Aucun"],
    "HEURES_SUP": ["Admin", "Lecture", "Lecture", "Saisie", "Aucun", "Saisie", "Aucun"],
    "PERIODE_PAIE": ["Admin", "Lecture", "Lecture", "Saisie", "Lecture", "Aucun", "Aucun"],
    "PRIMES": ["Admin", "Lecture", "Lecture", "Saisie", "Aucun", "Aucun", "Aucun"],
    "AVANCES": ["Admin", "Lecture", "Lecture", "Saisie", "Aucun", "Aucun", "Aucun"],
    "PRETS": ["Admin", "Lecture", "Lecture", "Saisie", "Aucun", "Aucun", "Aucun"],
    "MOUVEMENTS_PAIE": ["Admin", "Lecture", "Lecture", "Saisie", "Aucun", "Aucun", "Aucun"],
    "PAIE_ENTETE": ["Admin", "Lecture", "Lecture", "Saisie", "Lecture", "Aucun", "Aucun"],
    "CALCUL_PAIE": ["Admin", "Lecture", "Lecture", "Saisie", "Lecture", "Aucun", "Aucun"],
    "BULLETIN": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Aucun", "Aucun"],
    "SIMULATION_12M": ["Admin", "Lecture", "Lecture", "Lecture", "Saisie", "Aucun", "Aucun"],
    "HISTORIQUE_PAIE": ["Admin", "Lecture", "Lecture", "Saisie", "Lecture", "Aucun", "Aucun"],
    "VALIDATIONS_PAIE": ["Admin", "Saisie", "Saisie", "Saisie", "Saisie", "Aucun", "Aucun"],
    "ETAT_BANCAIRE": ["Admin", "Lecture", "Lecture", "Lecture", "Saisie", "Aucun", "Aucun"],
    "ETAT_CNSS": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Aucun", "Aucun"],
    "ETAT_FISCAL": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Aucun", "Aucun"],
    "ECRITURES_COMPTABLES": ["Admin", "Lecture", "Aucun", "Lecture", "Saisie", "Aucun", "Aucun"],
    "VENTILATION_ANALYTIQUE": ["Admin", "Lecture", "Lecture", "Lecture", "Saisie", "Lecture", "Aucun"],
    "ADMINISTRATION_GENERALE": ["Admin", "Lecture", "Lecture", "Aucun", "Lecture", "Aucun", "Lecture"],
    "DASHBOARD_RH": ["Admin", "Lecture", "Lecture", "Lecture", "Aucun", "Aucun", "Lecture"],
    "DASHBOARD_FINANCE": ["Admin", "Lecture", "Aucun", "Lecture", "Lecture", "Aucun", "Lecture"],
    "DASHBOARD_PROJET": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Lecture", "Lecture"],
    "ALERTES": ["Admin", "Lecture", "Saisie", "Lecture", "Aucun", "Aucun", "Aucun"],
    "AUDIT_LOG": ["Admin", "Lecture", "Aucun", "Aucun", "Aucun", "Aucun", "Aucun"],
    "UTILISATEURS": ["Admin", "Aucun", "Aucun", "Aucun", "Aucun", "Aucun", "Aucun"],
    "ADMIN_ACCES": ["Admin", "Aucun", "Aucun", "Aucun", "Aucun", "Aucun", "Aucun"],
    "GUIDE_UTILISATION": ["Admin", "Lecture", "Lecture", "Lecture", "Lecture", "Lecture", "Lecture"]
  },
  "rubriques": [
    {
      "code": "01",
      "titre": "PARAMÉTRAGE",
      "desc": "Société, période de paie, règles et barèmes"
    },
    {
      "code": "02",
      "titre": "RESSOURCES HUMAINES",
      "desc": "Dossiers du personnel, contrats et congés"
    },
    {
      "code": "03",
      "titre": "ACTIVITÉ",
      "desc": "Projets, présences, missions et heures supplémentaires"
    },
    {
      "code": "04",
      "titre": "RÉMUNÉRATION",
      "desc": "Variables de paie, calcul, bulletins et validation"
    },
    {
      "code": "05",
      "titre": "SORTIES & ÉTATS",
      "desc": "États bancaire, social, fiscal et comptable"
    },
    {
      "code": "06",
      "titre": "PILOTAGE & CONTRÔLE",
      "desc": "Tableaux de bord, alertes et traçabilité"
    }
  ],
  "accueil": {
    "kpi": [
      {
        "label": "EFFECTIF ACTIF",
        "value": 235,
        "sub": "sur 278 dossiers (dont 30 externes)"
      },
      {
        "label": "MASSE SALARIALE BRUTE",
        "value": 101763695.333333,
        "sub": "FCFA — brut indicatif du mois"
      },
      {
        "label": "NET À PAYER",
        "value": 92406585.3833333,
        "sub": "FCFA — total du mois"
      },
      {
        "label": "COÛT EMPLOYEUR",
        "value": 119797885.208333,
        "sub": "FCFA — brut + charges patronales"
      },
      {
        "label": "CONTRATS À RENOUVELER",
        "value": 6,
        "sub": "dans le délai d'alerte"
      },
      {
        "label": "CONGÉS EN ATTENTE",
        "value": 13,
        "sub": "demandes à traiter"
      }
    ],
    "statut": {
      "circuit": "Circuit de validation de la paie : EN COURS",
      "ecritures": "Écritures comptables : ÉQUILIBRÉ",
      "alertes": "Alertes ouvertes : 10   |   Net négatif : 0"
    },
    "titre": "ERP  RH  •  PAIE  •  CONTRATS",
    "soustitre": "BETON CONSULT TOGO   |   Bureau d'études & de contrôle — Génie civil   |   Période de paie : Novembre 2026",
    "version": "VERSION V9 — EXCEL 2019 | DONNÉES FICTIVES DE DÉMONSTRATION",
    "important": "IMPORTANT — Le fichier source contient des données de démonstration (noms fictifs et montants d'exemple). Remplace-les par les données réelles avant utilisation. Les paramètres sociaux et fiscaux doivent être vérifiés auprès des textes et organismes compétents au Togo avant tout paiement ou déclaration.",
    "pied": "Version V9 — régimes de travailleurs, catalogue de postes, 278 dossiers, Administration générale, comptes et droits. Structure des feuilles, colonnes et formules d'origine conservées. Compatible Excel 2019 (.xlsx, sans macro).",
    "aide_session": "Choisir l'identifiant puis saisir le code d'accès (masqué). Le menu se verrouille selon le rôle. Pour se déconnecter : effacer le code. Fonctionnement et limites : feuille ADMIN_ACCES.",
    "aide_nav": "NAVIGATION  —  chaque élément est cliquable ; chaque feuille a ses boutons « ↩ Accueil », « ◀ » et « ▶ »"
  },
  "users": [
    {
      "UtilisateurID": "USR-001",
      "NomComplet": "Administrateur (compte de démonstration)",
      "Login": "admin.demo",
      "Role": "Administrateur",
      "Actif": "Oui",
      "DerniereConnexion": "2026-11-28 08:30",
      "Commentaire": "Compte fictif",
      "StatutAcces": "Actif",
      "DebutAcces": "2026-01-01",
      "FinAcces": "",
      "AccesEffectif": "Oui",
      "CodeHash": 99248
    },
    {
      "UtilisateurID": "USR-002",
      "NomComplet": "Directeur général (démo)",
      "Login": "dg.demo",
      "Role": "Direction générale",
      "Actif": "Oui",
      "DerniereConnexion": "2026-11-27 17:10",
      "Commentaire": "Compte fictif",
      "StatutAcces": "Actif",
      "DebutAcces": "2026-01-01",
      "FinAcces": "",
      "AccesEffectif": "Oui",
      "CodeHash": 57398
    },
    {
      "UtilisateurID": "USR-003",
      "NomComplet": "Responsable RH (démo)",
      "Login": "rh.demo",
      "Role": "Ressources humaines",
      "Actif": "Oui",
      "DerniereConnexion": "2026-11-28 09:10",
      "Commentaire": "Compte fictif",
      "StatutAcces": "Actif",
      "DebutAcces": "2026-01-01",
      "FinAcces": "",
      "AccesEffectif": "Oui",
      "CodeHash": 63352
    },
    {
      "UtilisateurID": "USR-004",
      "NomComplet": "Gestionnaire de paie (démo)",
      "Login": "paie.demo",
      "Role": "Gestionnaire de paie",
      "Actif": "Oui",
      "DerniereConnexion": "2026-11-28 10:00",
      "Commentaire": "Compte fictif",
      "StatutAcces": "Actif",
      "DebutAcces": "2026-01-01",
      "FinAcces": "",
      "AccesEffectif": "Oui",
      "CodeHash": 5194
    },
    {
      "UtilisateurID": "USR-005",
      "NomComplet": "Responsable finance (démo)",
      "Login": "finance.demo",
      "Role": "Finance",
      "Actif": "Oui",
      "DerniereConnexion": "2026-11-26 15:45",
      "Commentaire": "Compte fictif",
      "StatutAcces": "Actif",
      "DebutAcces": "2026-01-01",
      "FinAcces": "",
      "AccesEffectif": "Oui",
      "CodeHash": 93428
    },
    {
      "UtilisateurID": "USR-006",
      "NomComplet": "Chef de projet (démo)",
      "Login": "projet.demo",
      "Role": "Chef de projet",
      "Actif": "Oui",
      "DerniereConnexion": "2026-11-24 11:05",
      "Commentaire": "Compte fictif",
      "StatutAcces": "Actif",
      "DebutAcces": "2026-01-01",
      "FinAcces": "",
      "AccesEffectif": "Oui",
      "CodeHash": 61532
    },
    {
      "UtilisateurID": "USR-007",
      "NomComplet": "Consultation seule (démo)",
      "Login": "consult.demo",
      "Role": "Consultation",
      "Actif": "Oui",
      "DerniereConnexion": "2026-11-25 09:00",
      "Commentaire": "Compte fictif — accès temporaire",
      "StatutAcces": "Actif",
      "DebutAcces": "2026-11-10",
      "FinAcces": "2027-03-31",
      "AccesEffectif": "Oui",
      "CodeHash": 63035
    },
    {
      "UtilisateurID": "USR-008",
      "NomComplet": "Ancien consultant (accès révoqué)",
      "Login": "ex.consultant",
      "Role": "Consultation",
      "Actif": "Non",
      "DerniereConnexion": "2026-11-18 16:30",
      "Commentaire": "Accès révoqué le 18/11/2026",
      "StatutAcces": "Révoqué",
      "DebutAcces": "2026-03-01",
      "FinAcces": "2026-11-18",
      "AccesEffectif": "Non",
      "CodeHash": 28790
    }
  ],
  "pins": {
    "admin.demo": "Admin@2026",
    "dg.demo": "Dg@2026",
    "rh.demo": "Rh@2026",
    "paie.demo": "Paie@2026",
    "finance.demo": "Fin@2026",
    "projet.demo": "Prj@2026",
    "consult.demo": "Cons@2026",
    "ex.consultant": "Ex@2026"
  },
  "admin_notes": {
    "sous_titre": "Organise l'accès au progiciel : comptes dans UTILISATEURS, rôles et droits ci-dessous, menu de l'ACCUEIL adapté au rôle de la session ouverte.",
    "limites": "À LIRE — LIMITES DE CETTE FEUILLE.  Excel n'est pas un serveur d'authentification : ce que vous configurez ici organise la navigation (menu de l'accueil verrouillé selon le rôle), le suivi des comptes, l'expiration et la révocation, mais n'empêche pas une personne qui possède le fichier de l'ouvrir et de lire n'importe quelle feuille.  Pour une protection réelle des données (salaires, dossiers) : hébergez le fichier sur OneDrive / SharePoint avec des droits par personne (retrait immédiat = révocation effective), ajoutez un mot de passe d'ouverture, et conservez les données sensibles dans un fichier séparé à accès restreint.",
    "titre_matrice": "MATRICE DES DROITS PAR FEUILLE  —  Admin · Saisie · Lecture · Aucun  (modifiable)"
  },
  "PARAMETRES": [
    {
      "Parametre": "Societe",
      "Valeur": "BETON CONSULT TOGO",
      "Commentaire": "Dénomination de l'entreprise"
    },
    {
      "Parametre": "Mois",
      "Valeur": 11,
      "Commentaire": "Calculé depuis PERIODE_PAIE (mode manuel ou automatique) — ne pas saisir ici."
    },
    {
      "Parametre": "Annee",
      "Valeur": 2026,
      "Commentaire": "Calculée depuis PERIODE_PAIE — ne pas saisir ici."
    },
    {
      "Parametre": "CNSS Salarie",
      "Valeur": 0.04,
      "Commentaire": "Taux paramétrable — à vérifier avant usage"
    },
    {
      "Parametre": "CNSS Employeur",
      "Valeur": 0.175,
      "Commentaire": "Taux patronal étudié : 17,5 % — validation réglementaire préalable obligatoire"
    },
    {
      "Parametre": "BaseJoursMensuelle",
      "Valeur": 30,
      "Commentaire": "Base de proratisation utilisée par le modèle"
    },
    {
      "Parametre": "TauxHeureSupplementaire",
      "Valeur": 1.15,
      "Commentaire": "Coefficient indicatif à remplacer selon les règles applicables"
    },
    {
      "Parametre": "Devise",
      "Valeur": "FCFA",
      "Commentaire": "Devise d'affichage"
    },
    {
      "Parametre": "EmailRH",
      "Valeur": "",
      "Commentaire": "Adresse de contact RH"
    },
    {
      "Parametre": "TelephoneRH",
      "Valeur": "",
      "Commentaire": "Téléphone de contact RH"
    },
    {
      "Parametre": "TauxIRPPIndicatif",
      "Valeur": 0,
      "Commentaire": "Laisser à 0 tant que le barème fiscal applicable n'est pas paramétré et validé"
    },
    {
      "Parametre": "AMU Salarie",
      "Valeur": 0.05,
      "Commentaire": "Taux étudié : 5 % — à valider selon situation"
    },
    {
      "Parametre": "AMU Employeur",
      "Valeur": 0.05,
      "Commentaire": "Taux étudié : 5 % — à valider selon situation"
    },
    {
      "Parametre": "SMIG Mensuel",
      "Valeur": 52500,
      "Commentaire": "Montant de référence étudié — confirmer avant production"
    },
    {
      "Parametre": "TCS Active",
      "Valeur": "Non",
      "Commentaire": "Désactivée par défaut jusqu'à confirmation écrite de l'OTR"
    },
    {
      "Parametre": "Seuil Alerte Contrat",
      "Valeur": 30,
      "Commentaire": "Nombre de jours avant échéance"
    },
    {
      "Parametre": "Statut Donnees",
      "Valeur": "DEMONSTRATION — 238 collaborateurs présents (dossiers fictifs ; noms du référentiel conservés)",
      "Commentaire": "Les 278 dossiers de EMPLOYES sont fictifs (sauf les noms issus de REFERENTIEL_PERSONNEL) : à remplacer avant usage."
    },
    {
      "Parametre": "Regime",
      "Valeur": "TOGO",
      "Commentaire": "Ne pas appliquer aux salariés relevant du régime ivoirien"
    },
    {
      "Parametre": "DateReference",
      "Valeur": "2026-11-30",
      "Commentaire": "Date de référence = dernier jour du mois de paie : sert aux âges, anciennetés et indicateurs de la Direction."
    },
    {
      "Parametre": "PaieIDActif",
      "Valeur": "PAIE-2026-11",
      "Commentaire": "Identifiant de la paie du mois actif (clé des validations et de l'en-tête de paie)."
    },
    {
      "Parametre": "PresenceParDefaut",
      "Valeur": "Oui",
      "Commentaire": "Oui : sans ligne de présence pour le mois, les salariés « Actif » des régimes à présence par défaut (REGIMES_PERSONNEL) sont payés sur un mois complet."
    }
  ],
  "PARAMETRES_NOTE": "Cellules jaunes = saisie. Mois et Année (grisés) sont calculés depuis PERIODE_PAIE (mode manuel ou automatique).",
  "RUBRIQUES_PAIE": [
    {
      "Code": "1000",
      "Libelle": "Salaire de base",
      "Nature": "Gain"
    },
    {
      "Code": "2100",
      "Libelle": "Prime de transport",
      "Nature": "Gain"
    },
    {
      "Code": "2150",
      "Libelle": "Prime de projet",
      "Nature": "Gain"
    },
    {
      "Code": "2200",
      "Libelle": "Prime de rendement",
      "Nature": "Gain"
    },
    {
      "Code": "2300",
      "Libelle": "Prime de chantier",
      "Nature": "Gain"
    },
    {
      "Code": "2400",
      "Libelle": "Prime de responsabilité",
      "Nature": "Gain"
    },
    {
      "Code": "3000",
      "Libelle": "Remboursement de mission",
      "Nature": "Remboursement"
    },
    {
      "Code": "3100",
      "Libelle": "Heures supplémentaires",
      "Nature": "Gain"
    },
    {
      "Code": "5000",
      "Libelle": "Cotisation CNSS salarié",
      "Nature": "Retenue"
    },
    {
      "Code": "5100",
      "Libelle": "AMU salarié indicative",
      "Nature": "Retenue"
    },
    {
      "Code": "5200",
      "Libelle": "IRPP manuel",
      "Nature": "Retenue"
    },
    {
      "Code": "5300",
      "Libelle": "Avance sur salaire",
      "Nature": "Retenue"
    },
    {
      "Code": "5400",
      "Libelle": "Retenue prêt",
      "Nature": "Retenue"
    },
    {
      "Code": "5500",
      "Libelle": "Autres retenues",
      "Nature": "Retenue"
    }
  ],
  "BAREMES": [
    {
      "TrancheMin": 0,
      "TrancheMax": 600000,
      "Taux": 0,
      "Deduction": 0,
      "Commentaire": "Démo — à remplacer par le barème officiel validé",
      "Actif": "Oui"
    },
    {
      "TrancheMin": 600001,
      "TrancheMax": 1200000,
      "Taux": 0.05,
      "Deduction": 30000,
      "Commentaire": "Démo — à vérifier",
      "Actif": "Oui"
    },
    {
      "TrancheMin": 1200001,
      "TrancheMax": 2400000,
      "Taux": 0.1,
      "Deduction": 90000,
      "Commentaire": "Démo — à vérifier",
      "Actif": "Oui"
    },
    {
      "TrancheMin": 2400001,
      "TrancheMax": 4800000,
      "Taux": 0.15,
      "Deduction": 210000,
      "Commentaire": "Démo — à vérifier",
      "Actif": "Oui"
    },
    {
      "TrancheMin": 4800001,
      "TrancheMax": 999999999,
      "Taux": 0.2,
      "Deduction": 450000,
      "Commentaire": "Démo — à vérifier",
      "Actif": "Oui"
    }
  ],
  "ASSIETTES": [
    {
      "RubriqueCode": "1000",
      "LibelleAssiette": "Salaire de base",
      "SoumisCNSS": "Oui",
      "SoumisIRPP": "Oui",
      "SoumisChargesPatronales": "Oui",
      "Commentaire": "Exemple fictif"
    },
    {
      "RubriqueCode": "2100",
      "LibelleAssiette": "Prime de transport",
      "SoumisCNSS": "Oui",
      "SoumisIRPP": "Oui",
      "SoumisChargesPatronales": "Oui",
      "Commentaire": "Exemple fictif"
    },
    {
      "RubriqueCode": "2150",
      "LibelleAssiette": "Prime de projet",
      "SoumisCNSS": "Oui",
      "SoumisIRPP": "Oui",
      "SoumisChargesPatronales": "Oui",
      "Commentaire": "Exemple fictif"
    },
    {
      "RubriqueCode": "3000",
      "LibelleAssiette": "Remboursement de mission",
      "SoumisCNSS": "Non",
      "SoumisIRPP": "Non",
      "SoumisChargesPatronales": "Non",
      "Commentaire": "Remboursement de frais — justificatifs requis"
    },
    {
      "RubriqueCode": "4000",
      "LibelleAssiette": "Heures supplémentaires",
      "SoumisCNSS": "Oui",
      "SoumisIRPP": "Oui",
      "SoumisChargesPatronales": "Oui",
      "Commentaire": "À confirmer selon régime applicable"
    }
  ],
  "PARAMETRES_CONVENTION": [
    {
      "Parametre": "Heures supplémentaires 41e à 48e",
      "Valeur": 0.2,
      "Unite": "Majoration",
      "Statut": "À vérifier",
      "Reference": "Convention collective interprofessionnelle du Togo 2026"
    },
    {
      "Parametre": "Heures supplémentaires au-delà de 48h",
      "Valeur": 0.4,
      "Unite": "Majoration",
      "Statut": "À vérifier",
      "Reference": "Convention collective interprofessionnelle du Togo 2026"
    },
    {
      "Parametre": "Travail supplémentaire jour dimanche / férié",
      "Valeur": 0.65,
      "Unite": "Majoration",
      "Statut": "À vérifier",
      "Reference": "Convention collective interprofessionnelle du Togo 2026"
    },
    {
      "Parametre": "Heures supplémentaires nuit semaine (22h-5h)",
      "Valeur": 0.65,
      "Unite": "Majoration",
      "Statut": "À vérifier",
      "Reference": "Convention collective interprofessionnelle du Togo 2026"
    },
    {
      "Parametre": "Heures supplémentaires nuit dimanche / férié",
      "Valeur": 1,
      "Unite": "Majoration",
      "Statut": "À vérifier",
      "Reference": "Convention collective interprofessionnelle du Togo 2026"
    },
    {
      "Parametre": "Prime ancienneté après 2 ans",
      "Valeur": 0.02,
      "Unite": "Taux",
      "Statut": "À vérifier",
      "Reference": "Progression exacte à confirmer article par article"
    },
    {
      "Parametre": "Progression ancienneté à partir de la 4e année",
      "Valeur": 0.01,
      "Unite": "Point / année",
      "Statut": "À vérifier",
      "Reference": "Modalités conventionnelles à confirmer"
    },
    {
      "Parametre": "Plafond prime ancienneté",
      "Valeur": 0.35,
      "Unite": "Taux",
      "Statut": "À vérifier",
      "Reference": "Convention collective interprofessionnelle du Togo 2026"
    },
    {
      "Parametre": "Congés payés",
      "Valeur": 30,
      "Unite": "Jours calendaires",
      "Statut": "À vérifier",
      "Reference": "Disposition étudiée"
    },
    {
      "Parametre": "13e mois",
      "Valeur": "Conditionnel",
      "Unite": "Non automatique",
      "Statut": "À vérifier",
      "Reference": "Ne pas générer automatiquement"
    }
  ],
  "CONVENTION_AVERTISSEMENT": "Les taux et modalités ci-dessus sont des paramètres issus du dossier de conception et doivent être validés article par article avant mise en production.",
  "BAREME_IRPP": [
    {
      "Min": 0,
      "Max": 900000,
      "Taux": 0,
      "Statut": "À valider",
      "Note": "Barème annuel reproduit du dossier de conception"
    },
    {
      "Min": 900001,
      "Max": 3000000,
      "Taux": 0.03,
      "Statut": "À valider",
      "Note": ""
    },
    {
      "Min": 3000001,
      "Max": 6000000,
      "Taux": 0.1,
      "Statut": "À valider",
      "Note": ""
    },
    {
      "Min": 6000001,
      "Max": 9000000,
      "Taux": 0.15,
      "Statut": "À valider",
      "Note": ""
    },
    {
      "Min": 9000001,
      "Max": 12000000,
      "Taux": 0.2,
      "Statut": "À valider",
      "Note": ""
    },
    {
      "Min": 12000001,
      "Max": 15000000,
      "Taux": 0.25,
      "Statut": "À valider",
      "Note": ""
    },
    {
      "Min": 15000001,
      "Max": 20000000,
      "Taux": 0.3,
      "Statut": "À valider",
      "Note": ""
    },
    {
      "Min": 20000001,
      "Max": "",
      "Taux": 0.35,
      "Statut": "À valider",
      "Note": "Mode de prélèvement mensuel à confirmer auprès de l'OTR"
    }
  ],
  "IRPP_NOTE": "L'IRPP demeure une saisie contrôlée dans CALCUL_PAIE (colonne P). Ne pas automatiser le prélèvement mensuel avant validation écrite de la méthode et des déductions applicables.",
  "REGIMES_COLS": [
    "Code", "Type de travailleur", "Population", "Mode de rémunération", "Document de paiement", "CNSS salarié",
    "CNSS employeur", "AMU", "Retenue à la source", "Congés payés", "Primes, HS, missions", "Durée max. (mois)",
    "Particularités et points de vigilance", "Statut", "Présence par défaut (mois complet)"
  ],
  "REGIMES": [
    [
      "CDI", "CDI", "Interne", "Salaire mensuel", "Bulletin de paie", "Oui", "Oui", "Oui", 0, "Oui", "Oui", "",
      "Contrat à durée indéterminée : paie complète, congés, primes, heures supplémentaires, missions.", "À VALIDER",
      "Oui"
    ],
    [
      "CDD", "CDD", "Interne", "Salaire mensuel", "Bulletin de paie", "Oui", "Oui", "Oui", 0, "Oui", "Oui", 24,
      "Terme précis obligatoire ; alerte avant échéance ; nombre et durée des renouvellements à contrôler (Code du travail, convention collective).",
      "À VALIDER", "Oui"
    ],
    [
      "STG", "Stage", "Interne", "Gratification mensuelle", "État de gratification", "Non", "Non", "Non", 0, "Non",
      "Non", 6,
      "Convention de stage tripartite ; pas de lien de subordination salarié ; gratification (SalaireBase = gratification) ; durée maximale à confirmer.",
      "À VALIDER", "Oui"
    ],
    [
      "ALT", "Alternance", "Interne", "Salaire mensuel réduit", "Bulletin de paie", "Oui", "Oui", "Oui", 0, "Oui",
      "Non", 24,
      "Contrat d'apprentissage / alternance : rémunération selon âge et niveau ; cotisations et exonérations à confirmer.",
      "À VALIDER", "Oui"
    ],
    [
      "CIN", "Consultance interne", "Interne", "Honoraires mensuels", "Note d'honoraires", "Non", "Non", "Non", 0.05,
      "Non", "Non", 36,
      "Consultant de longue durée intégré à l'équipe : honoraires mensuels sur note ; cotisations à sa charge ; retenue à la source à confirmer ; risque de requalification en contrat de travail à surveiller.",
      "À VALIDER", "Oui"
    ],
    [
      "CEX", "Consultance externe", "Externe", "Honoraires à la mission (taux journalier)", "Note d'honoraires",
      "Non", "Non", "Non", 0.05, "Non", "Non", "",
      "Intervenant ponctuel sollicité pour une mission précise (ex. contrôleur de travaux) : SalaireBase = taux journalier × 30 ; JoursPresence = jours prestés ; paiement sur note d'honoraires ; retenue à la source à confirmer.",
      "À VALIDER", "Non"
    ],
    [
      "JOU", "Journalier / temporaire de chantier", "Interne", "Salaire journalier", "Bulletin de paie", "Oui",
      "Oui", "Oui", 0, "Oui", "Oui", "",
      "Main-d'œuvre occasionnelle (chantier, laboratoire) : SalaireBase = taux journalier × 30 ; JoursPresence = jours travaillés ; déclaration sociale à confirmer.",
      "À VALIDER", "Non"
    ],
    [
      "INT", "Intérim / mise à disposition", "Externe", "Facture de l'agence ou du prestataire",
      "Facture prestataire", "Non", "Non", "Non", 0, "Non", "Non", "",
      "Personnel fourni par une agence ou une société de gardiennage / nettoyage : coût refacturé ; SalaireBase = coût mensuel facturé ; aucune cotisation en paie interne.",
      "À VALIDER", "Oui"
    ]
  ],
  "REGIMES_SOCIAUX": [
    ["CNSS TOGO", 0.04, 0.175, 0.05, 0.05, "Taux liés à PARAMETRES (modifiables là-bas)"],
    ["CNPS CÔTE D'IVOIRE", 0, 0, 0, 0, "À RENSEIGNER — taux de la succursale ivoirienne à saisir"],
    ["AUCUN", 0, 0, 0, 0, "Aucune cotisation en paie interne (consultants, stagiaires, intérim)"]
  ],
  "REGIMES_TEXTES": {
    "titre": "RÉGIMES DES TRAVAILLEURS — règles de paie et de contrat par type de personnel",
    "aide": "Chaque type de travailleur (interne ou externe) est traité selon sa spécificité : cotisations, retenue à la source, droits, durée maximale. Les cellules jaunes sont modifiables ; les taux sont indicatifs et doivent être validés (juridique / expert-comptable).",
    "sociaux": "RÉGIMES SOCIAUX — taux appliqués aux types de travailleurs soumis à cotisations",
    "mat_titre": "MODÈLE DE MATRICULE — durable, lisible et unique",
    "mat_1": "Format :  BCT-AAAA-NNNN  pour le personnel interne (salariés, stagiaires, alternants, journaliers, consultants internes)  ;  EXT-AAAA-NNNN  pour les intervenants externes (consultants externes, intérim).",
    "mat_2": "BCT / EXT = préfixe de l'entreprise et de la population ;  AAAA = année d'entrée (première embauche ou première mission) ;  NNNN = numéro d'ordre chronologique, jamais réattribué.",
    "mat_3": "Exemples :  BCT-2010-0023 (Directeur général, entré en 2010)  ·  BCT-2023-0144 (stagiaire, entrée en 2026)  ·  EXT-2026-0025 (consultant externe).",
    "mat_4": "Règles : le matricule ne change JAMAIS (même en cas de passage de CDD à CDI ou de départ) ; un ancien salarié repris garde son matricule ; ne jamais réutiliser un numéro. Le type de travailleur est une colonne distincte (TypeTravailleur) afin que le matricule reste stable.",
    "gen_titre": "GÉNÉRATEUR DU PROCHAIN MATRICULE",
    "gen_aide": "◀ Choisir la population et la date d'entrée : le prochain matricule libre s'affiche (à recopier dans EMPLOYES, colonne A).",
    "gen_pop": "Interne",
    "gen_date": "2026-12-01",
    "gen_num": 246,
    "gen_mat": "BCT-2026-0246"
  },
  "LISTES_REFERENCE": {
    "Nationalités": ["Togolaise", "Ivoirienne", "Béninoise", "Burkinabè", "Ghanéenne", "Nigériane", "Française", "Autre"],
    "Niveaux d'études": [
      "Sans diplôme / primaire", "BEPC / CAP", "Baccalauréat", "Bac+2 (BTS / DUT)", "Bac+3 (Licence)",
      "Bac+5 (Master / Ingénieur)", "Doctorat"
    ],
    "Motifs de sortie": [
      "Démission", "Fin de CDD", "Fin de stage", "Fin de mission", "Licenciement", "Départ à la retraite",
      "Rupture conventionnelle", "Abandon de poste", "Décès"
    ],
    "Banques": ["ECOBANK", "UTB", "ORABANK", "BOA", "BTD", "CORIS BANK"],
    "Catégories professionnelles": ["Cadre supérieur", "Cadre", "Agent de maîtrise", "Employé", "Ouvrier / agent d'exécution", "Stagiaire / apprenti"]
  },
  "LISTES_TEXTE": {
    "titre": "LISTES DE RÉFÉRENCE — valeurs proposées dans les listes déroulantes",
    "aide": "Ajouter une valeur dans la première cellule vide d'une colonne : elle apparaît aussitôt dans les listes déroulantes concernées."
  },
  "MATRICULES": [
    "BCT-2010-0023", "BCT-2017-0086", "BCT-2017-0081", "BCT-2014-0060", "BCT-2012-0038", "BCT-2025-0187",
    "BCT-2023-0143", "BCT-2008-0008", "BCT-2016-0075", "BCT-2009-0014", "BCT-2011-0034", "BCT-2011-0031",
    "BCT-2011-0035", "BCT-2008-0003", "BCT-2023-0139", "BCT-2020-0113", "BCT-2014-0056", "BCT-2013-0053",
    "BCT-2014-0055", "BCT-2011-0032", "BCT-2012-0045", "BCT-2020-0115", "BCT-2013-0046", "BCT-2020-0118",
    "BCT-2017-0083", "BCT-2015-0065", "BCT-2013-0047", "BCT-2021-0122", "BCT-2017-0082", "EXT-2026-0025",
    "BCT-2008-0001", "BCT-2008-0002", "BCT-2008-0004", "BCT-2008-0005", "BCT-2008-0006", "BCT-2008-0007",
    "BCT-2009-0009", "BCT-2009-0010", "BCT-2009-0011", "BCT-2009-0012", "BCT-2009-0013", "BCT-2009-0015",
    "BCT-2009-0016", "BCT-2009-0017", "BCT-2009-0018", "BCT-2009-0019", "BCT-2010-0020", "BCT-2010-0021",
    "BCT-2010-0022", "BCT-2010-0024", "BCT-2011-0025", "BCT-2011-0026", "BCT-2011-0027", "BCT-2011-0028",
    "BCT-2011-0029", "BCT-2011-0030", "BCT-2011-0033", "BCT-2011-0036", "BCT-2012-0037", "BCT-2012-0039",
    "BCT-2012-0040", "BCT-2012-0041", "BCT-2012-0042", "BCT-2012-0043", "BCT-2012-0044", "BCT-2013-0048",
    "BCT-2013-0049", "BCT-2013-0050", "BCT-2013-0051", "BCT-2013-0052", "BCT-2013-0054", "BCT-2014-0057",
    "BCT-2014-0058", "BCT-2014-0059", "BCT-2014-0061", "BCT-2014-0062", "BCT-2014-0063", "BCT-2015-0064",
    "BCT-2015-0066", "BCT-2015-0067", "BCT-2015-0068", "BCT-2015-0069", "BCT-2015-0070", "BCT-2015-0071",
    "BCT-2015-0072", "BCT-2016-0073", "BCT-2016-0074", "BCT-2016-0076", "BCT-2016-0077", "BCT-2016-0078",
    "BCT-2016-0079", "BCT-2016-0080", "BCT-2017-0084", "BCT-2017-0085", "BCT-2017-0087", "BCT-2017-0088",
    "BCT-2018-0089", "BCT-2018-0090", "BCT-2018-0091", "BCT-2018-0092", "BCT-2018-0093", "BCT-2018-0094",
    "BCT-2018-0095", "BCT-2019-0096", "BCT-2019-0097", "BCT-2019-0098", "BCT-2019-0099", "BCT-2019-0100",
    "BCT-2019-0101", "BCT-2019-0102", "BCT-2019-0103", "BCT-2019-0104", "BCT-2019-0105", "BCT-2019-0106",
    "BCT-2019-0107", "BCT-2019-0108", "BCT-2019-0109", "BCT-2020-0110", "BCT-2020-0111", "BCT-2020-0112",
    "BCT-2020-0114", "BCT-2020-0116", "BCT-2020-0117", "BCT-2020-0119", "BCT-2021-0120", "BCT-2021-0121",
    "BCT-2021-0123", "BCT-2021-0124", "BCT-2021-0125", "BCT-2021-0126", "BCT-2021-0127", "BCT-2021-0128",
    "BCT-2021-0129", "BCT-2022-0130", "BCT-2022-0131", "BCT-2022-0132", "BCT-2022-0133", "BCT-2022-0134",
    "BCT-2023-0135", "BCT-2023-0136", "BCT-2023-0137", "BCT-2023-0138", "BCT-2023-0140", "BCT-2023-0141",
    "BCT-2023-0142", "BCT-2023-0144", "BCT-2023-0145", "BCT-2024-0146", "BCT-2024-0147", "BCT-2024-0148",
    "BCT-2024-0149", "BCT-2024-0150", "BCT-2024-0151", "BCT-2024-0152", "BCT-2024-0153", "BCT-2024-0154",
    "BCT-2024-0155", "BCT-2024-0156", "BCT-2024-0157", "BCT-2024-0158", "BCT-2024-0159", "BCT-2024-0160",
    "BCT-2024-0161", "BCT-2024-0162", "BCT-2024-0163", "BCT-2024-0164", "BCT-2025-0165", "BCT-2025-0166",
    "BCT-2025-0167", "BCT-2025-0168", "BCT-2025-0169", "BCT-2025-0170", "BCT-2025-0171", "BCT-2025-0172",
    "BCT-2025-0173", "BCT-2025-0174", "BCT-2025-0175", "BCT-2025-0176", "BCT-2025-0177", "BCT-2025-0178",
    "BCT-2025-0179", "BCT-2025-0180", "BCT-2025-0181", "BCT-2025-0182", "BCT-2025-0183", "BCT-2025-0184",
    "BCT-2025-0185", "BCT-2025-0186", "BCT-2025-0188", "BCT-2025-0189", "BCT-2025-0190", "BCT-2025-0191",
    "BCT-2025-0192", "BCT-2025-0193", "BCT-2025-0194", "BCT-2025-0195", "BCT-2025-0196", "BCT-2025-0197",
    "BCT-2025-0198", "BCT-2025-0199", "BCT-2025-0200", "BCT-2025-0201", "BCT-2025-0202", "BCT-2025-0203",
    "BCT-2025-0204", "BCT-2025-0205", "BCT-2025-0206", "BCT-2025-0207", "BCT-2025-0208", "BCT-2025-0209",
    "BCT-2026-0210", "BCT-2026-0211", "BCT-2026-0212", "BCT-2026-0213", "BCT-2026-0214", "BCT-2026-0215",
    "BCT-2026-0216", "BCT-2026-0217", "BCT-2026-0218", "BCT-2026-0219", "BCT-2026-0220", "BCT-2026-0221",
    "BCT-2026-0222", "BCT-2026-0223", "BCT-2026-0224", "BCT-2026-0225", "BCT-2026-0226", "BCT-2026-0227",
    "BCT-2026-0228", "BCT-2026-0229", "BCT-2026-0230", "BCT-2026-0231", "BCT-2026-0232", "BCT-2026-0233",
    "BCT-2026-0234", "BCT-2026-0235", "BCT-2026-0236", "BCT-2026-0237", "BCT-2026-0238", "BCT-2026-0239",
    "BCT-2026-0240", "BCT-2026-0241", "BCT-2026-0242", "BCT-2026-0243", "BCT-2026-0244", "BCT-2026-0245",
    "EXT-2024-0001", "EXT-2025-0002", "EXT-2025-0003", "EXT-2025-0004", "EXT-2025-0005", "EXT-2025-0006",
    "EXT-2025-0007", "EXT-2025-0008", "EXT-2025-0009", "EXT-2025-0010", "EXT-2025-0011", "EXT-2025-0012",
    "EXT-2026-0013", "EXT-2026-0014", "EXT-2026-0015", "EXT-2026-0016", "EXT-2026-0017", "EXT-2026-0018",
    "EXT-2026-0019", "EXT-2026-0020", "EXT-2026-0021", "EXT-2026-0022", "EXT-2026-0023", "EXT-2026-0024",
    "EXT-2026-0026", "EXT-2026-0027", "EXT-2026-0028", "EXT-2026-0029", "EXT-2026-0030", "EXT-2026-0031",
    "EXT-2026-0032", "EXT-2026-0033"
  ],
  "AUDIT_COLS": ["Horodatage", "Utilisateur", "Action", "Module", "Identifiant", "AncienneValeur", "NouvelleValeur", "Commentaire"],
  "AUDIT": [
    [
      "2026-11-02 08:00", "admin.demo", "Création", "Paie", "PAIE-2026-11", "", "",
      "Ouverture de la paie de novembre 2026"
    ],
    [
      "2026-11-03 09:15", "rh.demo", "Import", "Employés", "278 dossiers", "", "",
      "Chargement du référentiel du personnel"
    ],
    [
      "2026-11-05 10:30", "rh.demo", "Mise à jour", "Contrats", "CTR-BCT-2009-0012", "", "",
      "Mise à jour fictive du contrat"
    ],
    [
      "2026-11-10 11:00", "admin.demo", "Création d'accès", "Utilisateurs", "consult.demo", "", "Actif",
      "Ouverture d'un accès en consultation"
    ],
    [
      "2026-11-18 16:40", "admin.demo", "Révocation d'accès", "Utilisateurs", "ex.consultant", "Actif", "Révoqué",
      "Fin de mission du consultant — accès révoqué"
    ],
    ["2026-11-20 14:05", "paie.demo", "Calcul", "Paie", "PAIE-2026-11", "", "", "Calcul de la paie du mois"],
    [
      "2026-11-25 09:20", "rh.demo", "Validation", "Paie", "Validation RH", "En attente", "Approuvé",
      "Validation RH de la paie"
    ]
  ]
};

/* Données de démonstration des modules 02 et 03 (colonnes saisies uniquement ; les champs calculés sont recalculés par l'application) */
const SEED2 = {
  "EMPLOYES": {
    "cols": ["Matricule", "Nom", "Prenom", "Sexe", "DateEmbauche", "ServiceID", "Banque", "Compte", "SalaireBase", "CNSS", "ProjetPrincipal", "Statut", "Poste", "TypeTravailleur", "DateNaissance", "Nationalite", "NiveauEtudes", "RegimeSocial", "DateSortie", "MotifSortie", "Origine", "Remarque"],
    "rows": [
      ["BCT-2010-0023","AKODENYON","Koudjo","M","2010-07-02","S001","ORABANK","ORA-77119156071",1780000,"CNSS-987490097","PRJ000","Actif","Directeur général","CDI","1964-02-25","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Référentiel — données à confirmer","Tous les noms, matricules, comptes et montants de cette version sont fictifs."],
      ["BCT-2017-0086","AGBOTE","Kodzo","M","2017-11-12","S001","ECOBANK","ECO-17373275381",1440000,"CNSS-147797260","PRJ000","Actif","Directeur technique","CDI","1973-07-18","Togolaise","Doctorat","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2017-0081","AKODENYON","Yolande","F","2017-02-20","S001","BTD","BTD-92343507867",1115000,"CNSS-564269958","PRJ010","Actif","Directeur des Ressources Humaines","CDI","1966-03-14","Ghanéenne","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2014-0060","EKPE","Kodjo","M","2014-10-19","S001","CORIS BANK","COR-27104700800",1255000,"CNSS-288339699","PRJ000","Actif","Directeur Financier et Comptable","CDI","1966-06-01","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2012-0038","SEGBEDJI","Koffi","M","2012-06-16","S001","CORIS BANK","COR-26541892340",1075000,"CNSS-902097330","PRJ000","Actif","Directeur Stratégies et Développement","CDI","1965-04-30","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2025-0187","GADAGBE","Kwami","M","2025-08-04","S001","ORABANK","ORA-89500777528",745000,"CNSS-464653554","PRJ000","Actif","Responsable Juridique","CDI","1976-12-10","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2023-0143","PIDABI","Essoyodou","M","2023-10-14","S011","BOA","BOA-11363399414",565000,"CNSS-908570260","PRJ007","Actif","Ingénieur hydraulicien / AEP","CDI","1975-05-11","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2008-0008","NAYO","Kodjo","M","2008-12-05","S011","CORIS BANK","COR-13986126328",490000,"CNSS-396658575","PRJ002","Actif","Environnementaliste","CDI","1972-01-10","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2016-0075","GNAMAH","Magla","F","2016-06-20","S011","ORABANK","ORA-59518416808",855000,"CNSS-102649086","PRJ003","Actif","Chef de division AEP – Aménagement – Environnement – Sociologie","CDI","1971-07-21","Togolaise","Doctorat","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2009-0014","DAPAH","Y. Audrey","F","2009-08-03","S010","CORIS BANK","COR-67609289459",525000,"CNSS-805308520","PRJ004","Actif","Ingénieur bâtiment","CDI","1974-09-03","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2011-0034","AMADOU","Zakaryao","M","2011-09-26","S008","ECOBANK","ECO-47880871204",345000,"CNSS-976484771","PRJ009","Actif","Topographe","CDI","1983-01-07","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2011-0031","AJAVON","Ayivi","M","2011-07-25","S008","BTD","BTD-52020556086",345000,"CNSS-245170039","PRJ003","Actif","Dessinateur-projeteur","CDI","1989-04-17","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2011-0035","AMEGAN","Kossi","M","2011-10-07","S009","CORIS BANK","COR-60580989135",555000,"CNSS-588741172","PRJ002","Actif","Ingénieur routier","CDI","1976-02-17","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2008-0003","TCHASSANTE","Ben Djelloun","M","2008-04-19","S009","BTD","BTD-34881445806",580000,"CNSS-254715561","PRJ008","Actif","Ingénieur ouvrages d'art","CDI","1983-11-01","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2023-0139","KPANDAN","Toï","M","2023-06-30","S007","BTD","BTD-69123637683",560000,"CNSS-700082067","PRJ011","Actif","Ingénieur géotechnicien","CDI","1991-12-12","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2020-0113","COMNA","Tchendé","M","2020-07-02","S007","UTB","UTB-90123370970",345000,"CNSS-543710777","PRJ011","Actif","Technicien de laboratoire","CDI","1989-02-28","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2014-0056","MELNA","Sonia","F","2014-04-18","S014","UTB","UTB-20133656951",915000,"CNPS-162332843","PRJ005","Actif","Responsable de succursale","CDI","1976-02-11","Ivoirienne","Bac+5 (Master / Ingénieur)","CNPS CÔTE D'IVOIRE","","","Référentiel — données à confirmer",""],
      ["BCT-2013-0053","NOGBLEVI","Elias","M","2013-11-23","S006","BOA","BOA-22465395268",595000,"CNSS-539660300","PRJ000","Actif","Responsable logistique et systèmes d'information","CDI","1993-02-07","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2014-0055","KOMLAN","Irène","F","2014-01-25","S013","ORABANK","ORA-30706812482",320000,"CNSS-997528618","PRJ002","Actif","Assistant(e) commercial(e) et montage des appels d'offres","CDI","1989-02-18","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2011-0032","SOGBALE","Anne","F","2011-08-25","S004","ORABANK","ORA-55236516871",265000,"CNSS-936629255","PRJ000","Actif","Assistant(e) comptable et RH","CDI","1989-12-10","Autre","Bac+2 (BTS / DUT)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2012-0045","LAWSON","Melaine","F","2012-10-13","S004","UTB","UTB-66883262053",280000,"CNSS-339837991","PRJ000","Actif","Assistant(e) comptable","CDI","1985-02-03","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2020-0115","GAMLI","Délali Adzo","F","2020-08-16","S004","CORIS BANK","COR-13628409137",290000,"CNSS-216164144","PRJ000","Actif","Assistant(e) de direction et secrétariat","CDI","1988-08-27","Togolaise","Baccalauréat","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2013-0046","KPANGO","Noëllie","F","2013-03-07","S004","ECOBANK","ECO-23878775475",315000,"CNSS-552482980","PRJ000","Actif","Assistant(e) de direction et secrétariat","CDI","1984-04-20","Togolaise","Baccalauréat","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2020-0118","DOH","M. Adjo","F","2020-10-31","S004","CORIS BANK","COR-10917522040",295000,"CNSS-359083365","PRJ000","Actif","Assistant(e) de direction et secrétariat","CDI","2000-06-27","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2017-0083","AKOUH","Ablodévi K.","M","2017-06-13","S012","CORIS BANK","COR-61080941395",410000,"CNSS-643571697","PRJ000","Actif","Chef de section Parc","CDI","1982-05-19","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Référentiel — données à confirmer",""],
      ["BCT-2015-0065","VIGNON","Komlan","M","2015-03-12","S012","ORABANK","ORA-92178669164",120000,"CNSS-364623175","PRJ000","Actif","Agent de sécurité","CDI","1990-12-04","Togolaise","Sans diplôme / primaire","CNSS TOGO","","","Poste du référentiel — titulaire fictif",""],
      ["BCT-2013-0047","DAOUDA","Abdoul","M","2013-05-26","S012","ORABANK","ORA-22473440129",190000,"CNSS-414860982","PRJ000","Actif","Agent de maintenance","CDI","1976-11-12","Béninoise","Sans diplôme / primaire","CNSS TOGO","","","Poste du référentiel — titulaire fictif",""],
      ["BCT-2021-0122","TCHALIM","Afi","F","2021-03-02","S012","ORABANK","ORA-39223598915",110000,"CNSS-118766576","PRJ000","Actif","Agent d'entretien","CDI","1968-04-16","Togolaise","Sans diplôme / primaire","CNSS TOGO","","","Poste du référentiel — titulaire fictif",""],
      ["BCT-2017-0082","DAOUDA","Tchilabalo","M","2017-03-08","S012","ECOBANK","ECO-10695520661",145000,"CNSS-962686694","PRJ000","Actif","Chauffeur","CDI","1975-08-21","Togolaise","Baccalauréat","CNSS TOGO","","","Poste du référentiel — titulaire fictif",""],
      ["EXT-2026-0025","ROUBAN","Noël","M","2026-05-14","S015","ECOBANK","ECO-15446434722",970000,"—","PRJ007","Actif","Expert / consultant externe (spécialité à préciser)","Consultance externe","1974-08-04","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Poste du référentiel — titulaire fictif",""],
      ["BCT-2008-0001","GBADAMASSI","Fidèle","M","2008-01-25","S002","ECOBANK","ECO-86052619087",585000,"CNSS-727909993","PRJ002","Actif","Ingénieur génie civil","CDI","1978-05-17","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2008-0002","KEKELI","Mawuli","M","2008-03-18","S002","CORIS BANK","COR-95507449787",615000,"CNSS-145252856","PRJ008","Actif","Ingénieur génie civil","CDI","1978-07-30","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2008-0004","KATAKPA","Sandrine","F","2008-08-04","S009","BOA","BOA-15168533552",565000,"CNSS-309643825","PRJ007","Actif","Ingénieur routier","CDI","1983-04-30","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2008-0005","DOSSEH","Innocent","M","2008-08-11","S003","ORABANK","ORA-21294496463",540000,"CNSS-127581622","PRJ001","Actif","Ingénieur de contrôle","CDI","1974-04-03","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2008-0006","BOUKARI","Victoire","F","2008-11-09","S004","ECOBANK","ECO-17269453968",380000,"CNSS-853136604","PRJ000","Actif","Comptable","CDI","1979-02-15","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2008-0007","WALLA","Rachel","F","2008-12-02","S004","ECOBANK","ECO-62093260345",305000,"CNSS-117922038","PRJ000","Actif","Trésorier / caissier","CDI","1981-04-10","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2009-0009","ZOUNON","Inès","F","2009-03-07","S003","ORABANK","ORA-26565593230",760000,"CNSS-962808885","PRJ004","Actif","Ingénieur résident","CDI","1978-04-28","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2009-0010","KOUMA","Victor","M","2009-03-21","S009","ORABANK","ORA-93727527711",690000,"CNSS-922543029","PRJ012","Actif","Ingénieur ouvrages d'art","CDI","1987-12-08","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2009-0011","YAKPA","Alassane","M","2009-04-14","S003","ORABANK","ORA-10859768041",860000,"CNSS-613916746","PRJ003","Actif","Chef de mission de contrôle","CDI","1984-06-04","Togolaise","Doctorat","CNSS TOGO","","","Fictif",""],
      ["BCT-2009-0012","TEKO","Essozimna","M","2009-06-07","S003","ECOBANK","ECO-71424241227",785000,"CNSS-841343762","PRJ009","Actif","Chef de mission de contrôle","CDI","1983-09-23","Béninoise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2009-0013","KASSA","Léopold","M","2009-06-20","S008","ECOBANK","ECO-95821064867",335000,"CNSS-676124127","PRJ011","Actif","Dessinateur-projeteur","CDI","1981-09-15","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2009-0015","KAGBARA","Délali","F","2009-09-05","S004","CORIS BANK","COR-91194187916",495000,"CNSS-137063872","PRJ000","Actif","Juriste","CDI","1989-04-01","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2009-0016","DJOBO","Innocent","M","2009-09-29","S009","BTD","BTD-97324743838",625000,"CNSS-552157935","PRJ003","Actif","Ingénieur VRD","CDI","1973-11-01","Autre","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2009-0017","ROUBAN","Prosper","M","2009-10-14","S003","ORABANK","ORA-70249860249",325000,"CNSS-675147472","PRJ003","Actif","Inspecteur de chantier","CDI","1988-07-21","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2009-0018","KOUMA","Raphaël","M","2009-10-18","S008","BTD","BTD-19164379031",415000,"CNSS-902510335","PRJ003","Actif","Chef de brigade topographique","CDI","1982-03-21","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2009-0019","AFANOU","Fabienne","F","2009-11-21","S003","UTB","UTB-89427219774",380000,"CNSS-406412459","PRJ009","Actif","Contrôleur de travaux","CDI","1969-12-07","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2010-0020","NABINE","Sylvain","M","2010-03-16","S011","ORABANK","ORA-40184386700",655000,"CNSS-339248524","PRJ009","Actif","Ingénieur hydraulicien / AEP","CDI","1988-12-19","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2010-0021","ZOUNON","Olivier","M","2010-05-10","S006","ECOBANK","ECO-22339044010",305000,"CNSS-409711146","PRJ000","Actif","Technicien informatique / support","CDI","1986-03-30","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2010-0022","MAWUENA","Serge","M","2010-06-11","S002","BTD","BTD-37216063356",565000,"CNSS-811481408","PRJ009","Actif","Ingénieur structures / béton armé","CDI","1978-01-04","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2010-0024","KOLANI","Ibrahim","M","2010-08-27","S002","BOA","BOA-42539254536",560000,"CNSS-901110947","PRJ005","Actif","Ingénieur génie civil","CDI","1973-11-08","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2011-0025","HOLONOU","Nestor","M","2011-01-08","S003","BTD","BTD-68530483546",420000,"CNSS-979391963","PRJ007","Actif","Contrôleur de travaux","CDI","1981-04-28","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2011-0026","LANTE","Selom","M","2011-04-11","S010","ECOBANK","ECO-27440380962",320000,"CNSS-505712109","PRJ002","Actif","Technicien supérieur bâtiment / électricité","CDI","1977-08-05","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2011-0027","AGBEMENU","Inès","F","2011-04-18","S013","CORIS BANK","COR-31622708896",620000,"CNSS-815363036","PRJ000","Actif","Chargé d'affaires","CDI","1983-08-12","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2011-0028","TOSSOU","Basile","M","2011-04-24","S002","ORABANK","ORA-69651971738",570000,"CNSS-470010975","PRJ012","Actif","Ingénieur chiffrage / économiste de la construction","CDI","1991-02-09","Béninoise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2011-0029","AGBANGLA","Valentin","M","2011-05-22","S007","CORIS BANK","COR-97289038576",535000,"CNSS-824941806","PRJ007","Actif","Chef de laboratoire","CDI","1988-08-24","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2011-0030","SANVEE","Akouvi","F","2011-07-12","S012","BOA","BOA-21770260090",90000,"CNSS-505528407","PRJ000","Actif","Agent d'entretien","CDI","1990-10-26","Togolaise","BEPC / CAP","CNSS TOGO","","","Fictif",""],
      ["BCT-2011-0033","SAMA","Marius","M","2011-09-13","S008","BOA","BOA-24691039636",305000,"CNSS-935246963","PRJ007","Actif","Dessinateur-projeteur","CDI","1991-02-07","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2011-0036","KOUDADJE","Josiane","F","2011-10-15","S002","UTB","UTB-82065498637",560000,"CNSS-764414442","PRJ006","Actif","Ingénieur structures / béton armé","CDI","1979-10-22","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2012-0037","SOSSOU","Jérôme","M","2012-03-26","S013","ORABANK","ORA-91953107159",540000,"CNSS-368676866","PRJ000","Actif","Responsable communication et marketing","CDI","1988-09-07","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2012-0039","WALLA","Ama","F","2012-07-08","S008","ECOBANK","ECO-81153767072",470000,"CNSS-966217605","PRJ007","Actif","Géomaticien / analyste SIG","CDI","1982-07-06","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2012-0040","DOSSEH","Pyabalo","M","2012-07-11","S002","BTD","BTD-80160923019",575000,"CNSS-472061323","PRJ005","Actif","Architecte","CDI","1992-01-12","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2012-0041","ABALO","Zacharie","M","2012-08-03","S002","UTB","UTB-62377894812",830000,"CNSS-913351073","PRJ012","Actif","Chef de département Études","CDI","1982-12-15","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2012-0042","YAKPA","Afi","F","2012-09-15","S009","BOA","BOA-16317503320",540000,"CNSS-785708763","PRJ010","Actif","Ingénieur VRD","CDI","1979-10-10","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2012-0043","DOSSEH","Dodji","M","2012-10-01","S007","ORABANK","ORA-17448196254",270000,"CNSS-754084095","PRJ001","Actif","Sondeur / chef de sondage","CDI","1989-11-19","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2012-0044","VOVOR","Dédé","F","2012-10-09","S004","CORIS BANK","COR-42957623803",390000,"CNSS-728700457","PRJ000","Actif","Gestionnaire de paie","CDI","1972-04-27","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2013-0048","FOLLY","Aïcha","F","2013-08-06","S006","BTD","BTD-20726954003",195000,"CNSS-161405582","PRJ000","Actif","Magasinier","CDI","1988-08-01","Togolaise","Baccalauréat","CNSS TOGO","","","Fictif",""],
      ["BCT-2013-0049","TCHANILE","Josiane","F","2013-08-06","S004","CORIS BANK","COR-30808334778",240000,"CNSS-611682525","PRJ000","Actif","Archiviste / documentaliste","CDI","1993-05-16","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2013-0050","IDRISSOU","Délali","F","2013-08-22","S002","UTB","UTB-56421064755",655000,"CNSS-240384837","PRJ009","Actif","Ingénieur structures / béton armé","CDI","1986-02-22","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2013-0051","PETCHEZI","Maxime","M","2013-09-02","S001","UTB","UTB-49653011121",740000,"CNSS-675202882","PRJ000","Actif","Responsable Qualité-Sécurité-Environnement (QSE)","CDI","1993-04-07","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2013-0052","BARANDAO","Tidiane","M","2013-11-02","S007","UTB","UTB-34242523957",645000,"CNSS-766816823","PRJ003","Actif","Ingénieur géotechnicien","CDI","1973-04-10","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2013-0054","DOSSEH","Josiane","F","2013-11-24","S007","BTD","BTD-85501090756",315000,"CNSS-455173581","PRJ004","Actif","Technicien de laboratoire","CDI","1993-04-24","Ghanéenne","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2014-0057","QUASHIE","Prisca","F","2014-05-26","S003","UTB","UTB-55455192995",595000,"CNSS-184165666","PRJ002","Actif","Ingénieur de contrôle","CDI","1992-08-25","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2014-0058","GBADAMASSI","Gérard","M","2014-08-22","S014","BOA","BOA-22436762649",290000,"CNPS-150185065","PRJ004","Actif","Assistant(e) de direction et secrétariat","CDI","1989-01-13","Togolaise","Baccalauréat","CNPS CÔTE D'IVOIRE","","","Fictif",""],
      ["BCT-2014-0059","NASSOU","Huguette","F","2014-09-04","S003","ECOBANK","ECO-86284107211",480000,"CNSS-862415878","PRJ007","Actif","Spécialiste HSE / sécurité chantier","CDI","1990-12-18","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2014-0061","ROUBAN","Victor","M","2014-10-20","S010","CORIS BANK","COR-51545020887",530000,"CNSS-843554320","PRJ004","Actif","Ingénieur électricien","CDI","1986-08-04","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2014-0062","AFANOU","Edem","M","2014-10-23","S002","BOA","BOA-58703121968",955000,"CNSS-306700209","PRJ008","Actif","Chef de département Études","CDI","1971-06-19","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2014-0063","GAGLO","Abdoul","M","2014-12-03","S002","ECOBANK","ECO-91409896175",545000,"CNSS-308566441","PRJ012","Actif","Ingénieur structures / béton armé","CDI","1986-09-11","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2015-0064","ATTIOGBE","Murielle","F","2015-01-17","S001","BOA","BOA-48145393708",1135000,"CNSS-517690814","PRJ000","Actif","Directeur des Opérations","CDI","1977-03-13","Togolaise","Doctorat","CNSS TOGO","","","Fictif",""],
      ["BCT-2015-0066","SANVEE","Hervé","M","2015-03-25","S008","BOA","BOA-67550844066",315000,"CNSS-442095615","PRJ007","Actif","Opérateur drone / photogrammètre","CDI","1994-09-23","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2015-0067","KATAKPA","Gisèle","F","2015-03-29","S004","BTD","BTD-64380740946",235000,"CNSS-739392779","PRJ000","Actif","Secrétaire / agent administratif","CDI","1977-05-02","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2015-0068","PANA","Danielle","F","2015-04-23","S004","BOA","BOA-15188023972",445000,"CNSS-263328625","PRJ000","Actif","Chargé de marchés / contrats","CDI","1983-10-16","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2015-0069","KPETIGO","Tchilabalo","M","2015-05-30","S003","ORABANK","ORA-27803798297",850000,"CNSS-940630140","PRJ006","Actif","Chef de mission de contrôle","CDI","1973-12-06","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2015-0070","KOLANI","Dédé","F","2015-07-14","S010","ECOBANK","ECO-36479908271",520000,"CNSS-436758553","PRJ007","Actif","Ingénieur bâtiment","CDI","1985-10-05","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2015-0071","EKLU","Wenceslas","M","2015-07-19","S012","BOA","BOA-67372723527",155000,"CNSS-157631087","PRJ000","Actif","Chauffeur","CDI","1982-11-04","Togolaise","Baccalauréat","CNSS TOGO","","","Fictif",""],
      ["BCT-2015-0072","AKLASSOU","Pyabalo","M","2015-07-22","S011","BTD","BTD-31190545765",565000,"CNSS-278860022","PRJ009","Actif","Ingénieur hydraulicien / AEP","CDI","1974-05-12","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2016-0073","GOMADO","Kodjo","M","2016-01-08","S003","ORABANK","ORA-19193694692",390000,"CNSS-783319505","PRJ006","Actif","Contrôleur de travaux","CDI","1973-02-14","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2016-0074","BATCHA","Tatiana","F","2016-04-25","S001","ECOBANK","ECO-50264688140",1375000,"CNSS-950173966","PRJ000","Actif","Directeur général adjoint","CDI","1970-03-07","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2016-0076","TOGBE","Ayité","M","2016-06-28","S005","ORABANK","ORA-99618429539",490000,"CNSS-679381656","PRJ009","Suspendu","Chargé de recrutement et formation","CDI","1972-05-29","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2016-0077","QUASHIE","Mariama","F","2016-08-14","S001","ECOBANK","ECO-95652761132",770000,"CNSS-801416286","PRJ000","Actif","Responsable Contrôle de gestion","CDI","1987-04-15","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2016-0078","DJOBO","Romain","M","2016-10-08","S004","BOA","BOA-42753887578",670000,"CNSS-336866616","PRJ000","Actif","Chef comptable","CDI","1990-03-30","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2016-0079","ROUBAN","Valentin","M","2016-11-30","S012","BOA","BOA-39295183377",130000,"CNSS-157129629","PRJ000","Actif","Chauffeur","CDI","1975-06-21","Togolaise","BEPC / CAP","CNSS TOGO","","","Fictif",""],
      ["BCT-2016-0080","FIAWOO","Délali","F","2016-12-06","S004","BOA","BOA-26384644992",435000,"CNSS-616046143","PRJ000","Actif","Chargé de marchés / contrats","CDI","1971-08-20","Béninoise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2017-0084","KATAKPA","Ama","F","2017-07-09","S011","BTD","BTD-73370989623",510000,"CNSS-748364547","PRJ001","Actif","Chargé de sauvegardes environnementales et sociales","CDI","1996-12-05","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2017-0085","DJATO","Kadidja","F","2017-09-15","S004","ORABANK","ORA-49991099013",350000,"CNSS-635275391","PRJ007","Actif","Comptable","CDI","1989-05-29","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2017-0087","AWESSO","Kossi","M","2017-12-05","S011","UTB","UTB-44872311090",475000,"CNSS-490129139","PRJ010","Actif","Sociologue","CDI","1968-02-12","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2017-0088","AGBANGLA","Fidèle","M","2017-12-21","S003","UTB","UTB-49209007696",780000,"CNSS-956334769","PRJ010","Actif","Ingénieur résident","CDI","1997-08-15","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2018-0089","PALANGA","Honoré","M","2018-05-22","S011","BTD","BTD-53787706383",585000,"—","PRJ010","Actif","Sociologue","Consultance interne","1988-02-29","Autre","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2018-0090","BARANDAO","Ibrahim","M","2018-06-03","S014","UTB","UTB-81102804571",625000,"CNPS-626591545","PRJ007","Actif","Chargé d'affaires succursale","CDI","1998-02-25","Togolaise","Bac+5 (Master / Ingénieur)","CNPS CÔTE D'IVOIRE","","","Fictif",""],
      ["BCT-2018-0091","SOSSOU","Serge","M","2018-07-29","S007","BOA","BOA-27465744579",220000,"CNSS-215508344","PRJ008","Actif","Laborantin","CDI","1980-03-05","Togolaise","Baccalauréat","CNSS TOGO","","","Fictif",""],
      ["BCT-2018-0092","KATAKPA","Délali","F","2018-08-08","S014","ECOBANK","ECO-52148406668",540000,"CNPS-155330140","PRJ007","Actif","Ingénieur génie civil","CDI","1976-01-16","Togolaise","Bac+3 (Licence)","CNPS CÔTE D'IVOIRE","","","Fictif",""],
      ["BCT-2018-0093","LOGO","Akouvi","F","2018-09-05","S013","ECOBANK","ECO-50027136232",765000,"CNSS-319577937","PRJ011","Actif","Responsable commercial(e)","CDI","1985-01-17","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2018-0094","ADOM","Cyrille","M","2018-09-15","S010","CORIS BANK","COR-68020001971",640000,"CNSS-720087128","PRJ012","Actif","Ingénieur mécanique / CVC","CDI","1989-02-26","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2018-0095","SOKPOR","Serge","M","2018-09-17","S002","ECOBANK","ECO-27261359882",340000,"CNSS-418885703","PRJ010","Actif","Métreur-vérificateur","CDI","1987-04-02","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2019-0096","KOUDADJE","Koféssi","F","2019-02-19","S005","UTB","UTB-29037214182",285000,"CNSS-723229481","PRJ000","Actif","Assistant(e) RH","CDI","1998-04-14","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2019-0097","KAGBARA","Adzo","F","2019-02-25","S007","BTD","BTD-41428813969",735000,"—","PRJ012","Actif","Ingénieur géotechnicien","Consultance interne","1983-08-08","Togolaise","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["BCT-2019-0098","BOUKARI","Messan","M","2019-02-27","S003","BOA","BOA-12689109726",510000,"CNSS-785623927","PRJ005","Actif","Contrôleur technique de construction","CDI","1975-10-05","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2019-0099","SOSSOU","Kossivi","M","2019-03-11","S011","ORABANK","ORA-41833631800",500000,"CNSS-625235918","PRJ008","Sorti","Environnementaliste","CDI","1976-11-26","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2024-12-06","Départ à la retraite","Fictif",""],
      ["BCT-2019-0100","VIGNON","Marius","M","2019-03-20","S002","BOA","BOA-17303861491",645000,"—","PRJ009","Actif","Ingénieur génie civil","Consultance interne","1962-01-05","Togolaise","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["BCT-2019-0101","IDRISSOU","Xavier","M","2019-04-01","S012","BTD","BTD-44900916392",135000,"CNSS-234845604","PRJ000","Actif","Agent de sécurité","CDI","1976-06-18","Togolaise","BEPC / CAP","CNSS TOGO","","","Fictif",""],
      ["BCT-2019-0102","SANVEE","Selom","M","2019-04-03","S010","ORABANK","ORA-88816355126",635000,"CNSS-320436846","PRJ005","Actif","Ingénieur énergie / énergies renouvelables","CDI","1998-10-17","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2019-0103","MENSAH","Yolène","F","2019-04-09","S013","BOA","BOA-19045788463",610000,"CNSS-302491678","PRJ000","Actif","Chargé d'affaires","CDI","1978-07-29","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2019-0104","YOVO","Kokou","M","2019-07-31","S002","ORABANK","ORA-23226447255",575000,"CNSS-612077572","PRJ006","Actif","Architecte","CDI","1992-10-16","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2019-0105","WALLA","Edem","M","2019-08-12","S002","BOA","BOA-35847479694",510000,"CNSS-226025156","PRJ003","Sorti","Ingénieur bâtiment","CDI","1987-04-11","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2024-10-16","Licenciement","Fictif",""],
      ["BCT-2019-0106","BAKAI","Abla","F","2019-08-17","S004","BOA","BOA-68090555784",240000,"CNSS-371985761","PRJ000","Suspendu","Assistant(e) comptable","CDI","1983-04-17","Togolaise","Baccalauréat","CNSS TOGO","","","Fictif",""],
      ["BCT-2019-0107","PALANGA","Sylvain","M","2019-09-05","S008","CORIS BANK","COR-46377000552",425000,"CNSS-773580239","PRJ011","Actif","Chef de brigade topographique","CDI","1987-08-28","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2019-0108","VOVOR","Hortense","F","2019-11-16","S008","UTB","UTB-60583910458",360000,"CNSS-611709587","PRJ003","Actif","Topographe","CDI","1978-10-11","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2019-0109","ATTIOGBE","Urbain","M","2019-12-01","S001","UTB","UTB-88063257460",680000,"CNSS-385269071","PRJ000","Sorti","Responsable Qualité-Sécurité-Environnement (QSE)","CDI","1987-02-11","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2024-06-21","Décès","Fictif",""],
      ["BCT-2020-0110","SANVEE","Huguette","F","2020-01-28","S008","ECOBANK","ECO-92767474243",665000,"—","PRJ007","Actif","Ingénieur géomètre-topographe","Consultance interne","1965-05-14","Togolaise","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["BCT-2020-0111","NASSOU","Nestor","M","2020-04-24","S002","BTD","BTD-77948724153",660000,"—","PRJ007","Actif","Ingénieur structures / béton armé","Consultance interne","1973-12-19","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2020-0112","KEKELI","Mawussi","F","2020-06-03","S011","ECOBANK","ECO-64706878935",630000,"CNSS-610440485","PRJ009","Sorti","Expert en réinstallation (PAR)","CDI","1992-04-18","Togolaise","Bac+3 (Licence)","CNSS TOGO","2026-03-08","Rupture conventionnelle","Fictif",""],
      ["BCT-2020-0114","KPETIGO","Gilbert","M","2020-07-24","S008","UTB","UTB-12269418249",600000,"CNSS-263461722","PRJ012","Actif","Ingénieur géomètre-topographe","CDI","1989-04-25","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2020-0116","NABINE","Urbain","M","2020-09-21","S001","ORABANK","ORA-78819290714",1080000,"—","PRJ000","Actif","Conseiller du Directeur général","Consultance interne","1977-08-01","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2020-0117","DOSSEH","Rachel","F","2020-10-24","S006","ORABANK","ORA-13313671757",500000,"—","PRJ000","Actif","Développeur / analyste applicatif","Consultance interne","1970-11-21","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2020-0119","YAWOVI","Serge","M","2020-11-10","S004","ORABANK","ORA-62179399110",300000,"CNSS-638254798","PRJ011","Sorti","Assistant(e) de direction et secrétariat","CDI","1992-02-13","Burkinabè","Bac+3 (Licence)","CNSS TOGO","2026-02-19","Licenciement","Fictif",""],
      ["BCT-2021-0120","EKLU","Rakiatou","F","2021-01-24","S004","BTD","BTD-14478566513",195000,"CNSS-115401708","PRJ000","Actif","Standardiste / réceptionniste","CDI","2000-07-23","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2021-0121","SOSSOU","Victor","M","2021-02-21","S002","ECOBANK","ECO-98508782429",670000,"CNSS-214670402","PRJ007","Sorti","Ingénieur hydraulicien / AEP","CDI","1987-10-24","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2024-05-03","Démission","Fictif",""],
      ["BCT-2021-0123","TCHANILE","Nestor","M","2021-03-29","S011","BTD","BTD-10178200585",610000,"CNSS-770042024","PRJ007","Actif","Ingénieur assainissement","CDI","1984-12-10","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2021-0124","WOLOU","Edem","M","2021-07-04","S006","BOA","BOA-93338851921",530000,"CNSS-811086009","PRJ008","Sorti","Développeur / analyste applicatif","CDI","1976-07-27","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2025-10-09","Démission","Fictif",""],
      ["BCT-2021-0125","AWESSO","Gilbert","M","2021-07-21","S004","CORIS BANK","COR-38187932209",265000,"CNSS-539754526","PRJ000","Sorti","Assistant(e) comptable","CDI","1996-04-23","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","2026-02-22","Démission","Fictif",""],
      ["BCT-2021-0126","ETSE","Serge","M","2021-09-15","S002","ECOBANK","ECO-37674154677",590000,"CNSS-958939873","PRJ009","Suspendu","Ingénieur chiffrage / économiste de la construction","CDI","1972-08-05","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2021-0127","WALLA","Carine","F","2021-09-19","S003","ECOBANK","ECO-34732074840",820000,"—","PRJ002","Actif","Ingénieur résident","Consultance interne","1977-01-30","Togolaise","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["BCT-2021-0128","GAGLO","Valentin","M","2021-11-05","S002","BOA","BOA-27580722543",600000,"CNSS-510838814","PRJ007","Sorti","Ingénieur routier","CDI","1989-12-21","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2026-06-24","Démission","Fictif",""],
      ["BCT-2021-0129","ETSE","Kokou","M","2021-12-06","S004","CORIS BANK","COR-25407190343",435000,"CNSS-383199936","PRJ002","Sorti","Chargé de marchés / contrats","CDI","1980-06-15","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2024-04-07","Démission","Fictif",""],
      ["BCT-2022-0130","MAWUENA","Prisca","F","2022-05-29","S008","ORABANK","ORA-49956976591",310000,"CNSS-864059772","PRJ011","Actif","Topographe","CDI","1990-05-06","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2022-0131","KOLANI","Honoré","M","2022-06-15","S011","BTD","BTD-99113639980",735000,"—","PRJ007","Actif","Ingénieur hydraulicien / AEP","Consultance interne","1963-02-02","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2022-0132","NASSOU","Essozimna","M","2022-09-22","S004","ORABANK","ORA-87360452440",320000,"CNSS-176144286","PRJ000","Sorti","Assistant(e) de direction et secrétariat","CDI","1979-04-17","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","2025-08-09","Rupture conventionnelle","Fictif",""],
      ["BCT-2022-0133","AMEDOME","Armand","M","2022-10-14","S001","BTD","BTD-36651720944",485000,"CNSS-580930105","PRJ000","Sorti","Chargé de mission auprès de la Direction","CDI","1994-01-13","Béninoise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2025-02-16","Démission","Fictif",""],
      ["BCT-2022-0134","EKLU","Raphaël","M","2022-11-21","S012","CORIS BANK","COR-20864194810",280000,"CNSS-911437947","PRJ000","Actif","Mécanicien","CDI","1988-10-16","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2023-0135","YAWOVI","Fidèle","M","2023-04-04","S007","UTB","UTB-33112198512",215000,"CNSS-291119973","PRJ008","Actif","Laborantin","CDI","2002-06-27","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2023-0136","GOMADO","Maxime","M","2023-05-07","S002","ORABANK","ORA-54996231403",315000,"CNSS-788752531","PRJ007","Actif","Modélisateur / dessinateur BIM","CDI","1972-09-21","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2023-0137","EDORH","Laure","F","2023-05-21","S007","ECOBANK","ECO-62355345918",330000,"CNSS-732786551","PRJ007","Sorti","Sondeur / chef de sondage","CDI","1974-02-04","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","2026-09-11","Démission","Fictif",""],
      ["BCT-2023-0138","PETCHEZI","Isaac","M","2023-05-25","S012","UTB","UTB-39736513631",115000,"CNSS-473136557","PRJ000","Sorti","Gardien","CDI","1997-09-07","Togolaise","Sans diplôme / primaire","CNSS TOGO","2024-01-31","Rupture conventionnelle","Fictif",""],
      ["BCT-2023-0140","KALIPE","Nadège","F","2023-07-12","S011","BTD","BTD-68606210368",630000,"—","PRJ012","Actif","Environnementaliste","Consultance interne","1987-01-04","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2023-0141","ZEKPA","Dédé","F","2023-08-09","S013","UTB","UTB-99851745382",305000,"CNSS-331159620","PRJ000","Actif","Assistant(e) commercial(e) et montage des appels d'offres","CDI","1990-07-15","Togolaise","Baccalauréat","CNSS TOGO","","","Fictif",""],
      ["BCT-2023-0142","IDRISSOU","Bintou","F","2023-09-18","S003","UTB","UTB-66218474640",475000,"CNSS-699735533","PRJ011","Sorti","Spécialiste HSE / sécurité chantier","CDI","1983-11-04","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2024-07-01","Démission","Fictif",""],
      ["BCT-2023-0144","SAMA","Aïcha","F","2023-10-14","S004","BTD","BTD-62207456572",75000,"—","PRJ000","Sorti","Stagiaire (administration / gestion)","Stage","2003-08-12","Autre","Bac+3 (Licence)","AUCUN","2024-02-26","Fin de stage","Fictif",""],
      ["BCT-2023-0145","DEGBEY","Gérard","M","2023-11-10","S006","BTD","BTD-69920572116",495000,"CNSS-104756020","PRJ008","Actif","Administrateur systèmes et réseaux","CDI","1998-02-28","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2024-0146","YAKPA","Joël","M","2024-01-13","S003","CORIS BANK","COR-13685617081",605000,"CNSS-974204427","PRJ005","Actif","Ingénieur de contrôle","CDI","1982-09-08","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2024-0147","SANVEE","Edem","M","2024-01-24","S011","BTD","BTD-36553082588",590000,"CNSS-577115718","PRJ007","Actif","Environnementaliste","CDI","1983-12-06","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2024-0148","DJATO","Komlan","M","2024-01-25","S012","ECOBANK","ECO-59684531786",165000,"CNSS-230984793","PRJ000","Actif","Agent de maintenance","CDI","2000-12-19","Togolaise","Baccalauréat","CNSS TOGO","","","Fictif",""],
      ["BCT-2024-0149","DEGBEY","Pyabalo","M","2024-02-05","S007","BOA","BOA-99362848347",280000,"CNSS-654571015","PRJ002","Sorti","Sondeur / chef de sondage","CDD","1975-02-17","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","2025-02-13","Fin de CDD","Fictif",""],
      ["BCT-2024-0150","ASSIH","Koami","M","2024-03-11","S006","ECOBANK","ECO-88052908042",590000,"—","PRJ000","Actif","Administrateur systèmes et réseaux","Consultance interne","1984-03-19","Togolaise","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["BCT-2024-0151","BAKAI","Irma","F","2024-04-08","S003","BOA","BOA-39976745826",775000,"CNSS-581571604","PRJ007","Actif","Ingénieur résident","CDI","1983-04-07","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2024-0152","PANA","Blaise","M","2024-04-19","S008","BTD","BTD-85981998286",345000,"CNSS-523919690","PRJ007","Sorti","Topographe","CDD","1991-04-11","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","2025-10-12","Fin de CDD","Fictif",""],
      ["BCT-2024-0153","TCHALIM","Sename","M","2024-05-11","S002","BTD","BTD-43587499245",585000,"CNSS-773306063","PRJ010","Actif","Ingénieur génie civil","CDI","1994-03-19","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2024-0154","KEKELI","Akossiwa","F","2024-05-13","S004","ORABANK","ORA-71820932028",270000,"CNSS-950309920","PRJ000","Sorti","Assistant(e) comptable et RH","CDD","1980-11-08","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","2025-11-13","Fin de CDD","Fictif",""],
      ["BCT-2024-0155","AMEDOME","Koffi","M","2024-06-23","S002","UTB","UTB-92255304545",580000,"CNSS-395542017","PRJ007","Sorti","Ingénieur hydraulicien / AEP","CDI","1979-08-01","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2026-05-28","Démission","Fictif",""],
      ["BCT-2024-0156","EKLU","Fidèle","M","2024-07-17","S006","CORIS BANK","COR-33164661609",590000,"CNSS-755880280","PRJ011","Sorti","Responsable des achats","CDI","1990-09-25","Autre","Bac+5 (Master / Ingénieur)","CNSS TOGO","2025-03-08","Démission","Fictif",""],
      ["BCT-2024-0157","TEKO","Wilfried","M","2024-08-02","S002","UTB","UTB-50648224389",80000,"—","PRJ009","Sorti","Stagiaire (ingénierie)","Stage","2001-02-07","Togolaise","Bac+3 (Licence)","AUCUN","2025-01-25","Fin de stage","Fictif",""],
      ["BCT-2024-0158","KOUMA","Zacharie","M","2024-08-18","S007","BTD","BTD-64268423758",345000,"CNSS-655887892","PRJ008","Actif","Technicien de laboratoire","CDI","1980-03-14","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2024-0159","ETSE","Basile","M","2024-08-31","S008","BOA","BOA-22346593614",130000,"CNSS-820587131","PRJ001","Sorti","Aide-topographe","Journalier / temporaire de chantier","1990-04-18","Togolaise","BEPC / CAP","CNSS TOGO","2026-03-30","Fin de mission","Fictif",""],
      ["BCT-2024-0160","KEKELI","Joël","M","2024-09-18","S002","ECOBANK","ECO-49475866559",560000,"CNSS-256721652","PRJ004","Sorti","Ingénieur transport / trafic","CDI","1974-02-11","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2025-03-12","Abandon de poste","Fictif",""],
      ["BCT-2024-0161","TOGBE","Carine","F","2024-10-03","S006","ORABANK","ORA-81571042687",695000,"CNSS-164393416","PRJ000","Sorti","Responsable logistique et systèmes d'information","CDD","1985-07-16","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2025-07-09","Fin de CDD","Fictif",""],
      ["BCT-2024-0162","KOUMA","Enyonam","F","2024-11-07","S006","UTB","UTB-50331209194",620000,"CNSS-991471304","PRJ000","Sorti","Responsable des achats","CDD","1983-02-13","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2025-10-28","Fin de CDD","Fictif",""],
      ["BCT-2024-0163","SODJI","Messan","M","2024-11-11","S004","UTB","UTB-92812122538",75000,"—","PRJ000","Sorti","Stagiaire (administration / gestion)","Stage","2004-01-11","Togolaise","Bac+3 (Licence)","AUCUN","2025-04-15","Fin de stage","Fictif",""],
      ["BCT-2024-0164","DEGBEY","Armand","M","2024-12-29","S002","CORIS BANK","COR-70571409401",650000,"—","PRJ010","Actif","Architecte","Consultance interne","1961-06-15","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2025-0165","VOVOR","Akouvi","F","2025-01-13","S010","BOA","BOA-58206708947",735000,"—","PRJ007","Actif","Ingénieur énergie / énergies renouvelables","Consultance interne","1980-10-10","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2025-0166","PETCHEZI","Landry","M","2025-01-21","S004","BTD","BTD-77485712640",210000,"CNSS-742770531","PRJ000","Sorti","Assistant administratif","CDI","1994-02-02","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","2026-07-28","Abandon de poste","Fictif",""],
      ["BCT-2025-0167","ZEKPA","Maxime","M","2025-01-24","S002","ECOBANK","ECO-66308105405",590000,"CNSS-922024193","PRJ012","Sorti","Ingénieur planification / ordonnancement","CDD","1979-08-12","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2026-07-14","Fin de CDD","Fictif",""],
      ["BCT-2025-0168","AMETEPE","Moussa","M","2025-01-31","S006","BTD","BTD-69935527118",490000,"CNSS-687194835","PRJ000","Sorti","Administrateur systèmes et réseaux","CDD","1988-05-22","Béninoise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2025-08-09","Fin de CDD","Fictif",""],
      ["BCT-2025-0169","QUASHIE","Nestor","M","2025-02-12","S005","CORIS BANK","COR-76051901557",430000,"CNSS-283917651","PRJ000","Sorti","Chargé de recrutement et formation","CDD","1997-10-07","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2026-02-08","Fin de CDD","Fictif",""],
      ["BCT-2025-0170","FIAWOO","Prosper","M","2025-02-25","S004","ORABANK","ORA-24072188186",200000,"CNSS-992455548","PRJ000","Sorti","Standardiste / réceptionniste","CDD","1973-01-30","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","2026-08-12","Fin de CDD","Fictif",""],
      ["BCT-2025-0171","PETCHEZI","Dodji","M","2025-03-02","S009","UTB","UTB-33493453754",750000,"—","PRJ002","Actif","Ingénieur routier","Consultance interne","1964-09-23","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2025-0172","KPETIGO","Kossi","M","2025-03-07","S012","BTD","BTD-75893511199",135000,"CNSS-484935890","PRJ000","Actif","Chauffeur","CDI","1971-08-02","Togolaise","BEPC / CAP","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0173","TCHANILE","Koami","M","2025-03-17","S006","BOA","BOA-88440974810",185000,"CNSS-189718686","PRJ000","Actif","Magasinier","Journalier / temporaire de chantier","1978-07-09","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0174","ADOTEVI","Kokou","M","2025-03-19","S003","CORIS BANK","COR-12380387510",615000,"CNSS-295600623","PRJ004","Actif","Contrôleur technique de construction","CDI","1976-07-26","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0175","SOKPOR","Ibrahim","M","2025-03-23","S006","ORABANK","ORA-40815563941",505000,"CNSS-241428276","PRJ000","Actif","Responsable des achats","CDI","1990-06-07","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0176","PANA","Afi","F","2025-04-22","S014","ECOBANK","ECO-91165161315",545000,"CNPS-344692719","PRJ004","Actif","Ingénieur génie civil","CDD","1989-11-25","Ivoirienne","Bac+5 (Master / Ingénieur)","CNPS CÔTE D'IVOIRE","","","Fictif",""],
      ["BCT-2025-0177","SAMA","Léopold","M","2025-05-30","S002","BTD","BTD-29660662290",335000,"CNSS-962480925","PRJ007","Actif","Métreur-vérificateur","CDI","1984-09-18","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0178","AHADJI","Moussa","M","2025-06-03","S012","BOA","BOA-70853081271",105000,"CNSS-939754542","PRJ009","Actif","Coursier / planton","CDD","1990-07-29","Togolaise","BEPC / CAP","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0179","TEKO","Kpatcha","M","2025-06-13","S011","BTD","BTD-59015763252",110000,"CNSS-513436769","PRJ007","Sorti","Enquêteur social","Journalier / temporaire de chantier","1992-03-06","Togolaise","Baccalauréat","CNSS TOGO","2026-05-06","Fin de mission","Fictif",""],
      ["BCT-2025-0180","BOUKARI","Abdoul","M","2025-06-22","S007","ECOBANK","ECO-79202730664",125000,"CNSS-244330568","PRJ011","Actif","Aide-laborantin","Journalier / temporaire de chantier","1984-06-04","Togolaise","Baccalauréat","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0181","DAOUDA","Bakari","M","2025-06-29","S008","UTB","UTB-11791165934",120000,"CNSS-246833610","PRJ002","Actif","Aide-topographe","Journalier / temporaire de chantier","1979-01-07","Togolaise","BEPC / CAP","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0182","EDORH","Bintou","F","2025-06-29","S009","BOA","BOA-28876120128",550000,"CNSS-189802207","PRJ006","Actif","Ingénieur routier","CDD","1978-10-17","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0183","SANVEE","Kokou","M","2025-07-04","S003","UTB","UTB-77481268618",370000,"CNSS-789925135","PRJ011","Actif","Contrôleur de travaux","CDD","1988-09-18","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0184","VOVOR","Noël","M","2025-07-17","S002","ORABANK","ORA-96316001829",545000,"CNSS-572874922","PRJ011","Actif","Urbaniste / aménagiste","CDI","1981-02-25","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0185","YAWOVI","Olivier","M","2025-07-26","S005","CORIS BANK","COR-24686270630",480000,"CNSS-201418295","PRJ000","Sorti","Gestionnaire RH","CDD","1975-02-20","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","2026-07-20","Fin de CDD","Fictif",""],
      ["BCT-2025-0186","SANVEE","Blaise","M","2025-07-30","S003","BTD","BTD-15256535956",240000,"CNSS-448277061","PRJ004","Actif","Surveillant de travaux / assistant contrôleur","CDD","1982-10-18","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0188","TCHANILE","Clarisse","F","2025-08-12","S002","CORIS BANK","COR-86939345895",640000,"CNSS-734967501","PRJ005","Actif","Ingénieur BIM Manager","CDI","1972-09-11","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0189","AKLASSOU","Gisèle","F","2025-08-16","S013","BOA","BOA-71846235722",355000,"CNSS-342879880","PRJ000","Actif","Infographiste / webmaster","CDD","1980-05-31","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0190","DJOBO","Bakari","M","2025-09-25","S011","ECOBANK","ECO-55608080881",475000,"CNSS-361948307","PRJ007","Actif","Chargé de sauvegardes environnementales et sociales","CDD","1981-06-14","Autre","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0191","KASSA","Tidiane","M","2025-09-29","S008","UTB","UTB-23566173980",155000,"CNSS-506873111","PRJ004","Actif","Aide-topographe","CDD","1996-09-22","Autre","Baccalauréat","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0192","SANVEE","Urbain","M","2025-10-19","S008","UTB","UTB-45584839743",120000,"CNSS-475021183","PRJ009","Actif","Aide-topographe","Journalier / temporaire de chantier","2004-06-26","Togolaise","BEPC / CAP","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0193","DJOBO","Délali","F","2025-10-20","S004","ECOBANK","ECO-52728286965",245000,"CNSS-288911271","PRJ007","Actif","Secrétaire / agent administratif","CDD","1985-02-22","Togolaise","Baccalauréat","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0194","KOUMA","Romain","M","2025-10-20","S013","ECOBANK","ECO-17626597248",615000,"CNSS-255447188","PRJ000","Actif","Chargé d'affaires","CDD","1983-05-18","Autre","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0195","MAWUENA","Rodrigue","M","2025-10-29","S003","ECOBANK","ECO-26789779943",265000,"CNSS-774568092","PRJ008","Actif","Surveillant de travaux / assistant contrôleur","Journalier / temporaire de chantier","1980-09-13","Burkinabè","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0196","GBADAMASSI","Thierry","M","2025-11-04","S010","ECOBANK","ECO-48585917993",90000,"CNSS-816973610","PRJ004","Actif","Technicien supérieur bâtiment / électricité","Alternance","2003-08-27","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0197","AGBO","Désiré","M","2025-11-08","S007","BOA","BOA-68506967976",275000,"CNSS-740796848","PRJ007","Actif","Sondeur / chef de sondage","Journalier / temporaire de chantier","1984-01-16","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0198","KOUMA","Tchilabalo","M","2025-11-17","S011","CORIS BANK","COR-23683774365",595000,"CNSS-997774200","PRJ009","Actif","Ingénieur hydraulicien / AEP","CDD","1992-09-07","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0199","TOGBE","Kodjo","M","2025-11-22","S008","BTD","BTD-95390468089",90000,"CNSS-515794804","PRJ002","Actif","Dessinateur-projeteur","Alternance","2004-11-07","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0200","QUASHIE","Basile","M","2025-12-03","S014","CORIS BANK","COR-68312820974",140000,"CNPS-465727379","PRJ007","Actif","Chauffeur","CDD","1995-03-17","Ivoirienne","BEPC / CAP","CNPS CÔTE D'IVOIRE","","","Fictif",""],
      ["BCT-2025-0201","KPETIGO","Patrice","M","2025-12-04","S008","UTB","UTB-97591360145",380000,"CNSS-909574174","PRJ012","Actif","Cartographe","CDI","1981-01-12","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0202","ETSE","Innocent","M","2025-12-05","S013","BTD","BTD-89878002949",395000,"CNSS-754938609","PRJ000","Actif","Chargé de veille et appels d'offres","CDD","1980-02-02","Béninoise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0203","BAKAI","Raphaël","M","2025-12-10","S008","BTD","BTD-95872098452",240000,"CNSS-865442855","PRJ007","Actif","Calqueur / dessinateur DAO","CDD","1974-02-28","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0204","ABALO","Moussa","M","2025-12-16","S003","ORABANK","ORA-39652226959",515000,"CNSS-595645096","PRJ007","Actif","Ingénieur de contrôle","CDD","1971-05-28","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0205","DEGBEY","Cyrille","M","2025-12-20","S013","CORIS BANK","COR-89977732731",610000,"CNSS-225974461","PRJ011","Sorti","Responsable communication et marketing","CDI","1981-06-27","Togolaise","Bac+3 (Licence)","CNSS TOGO","2026-10-01","Démission","Fictif",""],
      ["BCT-2025-0206","DAOUDA","Hawa","F","2025-12-24","S003","BOA","BOA-80481699245",555000,"CNSS-412838599","PRJ007","Actif","Ingénieur de contrôle","CDD","1996-01-13","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0207","FOLLY","Wilfried","M","2025-12-25","S002","BOA","BOA-99344528996",575000,"CNSS-872304816","PRJ009","Actif","Ingénieur chiffrage / économiste de la construction","CDD","1989-01-25","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0208","AKPAKI","Serge","M","2025-12-29","S007","BOA","BOA-32457007718",225000,"CNSS-621737365","PRJ012","Actif","Laborantin","Journalier / temporaire de chantier","1978-02-23","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2025-0209","NASSOU","Urbain","M","2025-12-29","S012","ORABANK","ORA-13859684260",150000,"CNSS-694682154","PRJ002","Actif","Chauffeur","CDD","1969-06-09","Togolaise","Baccalauréat","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0210","SEDDOH","Joël","M","2026-01-07","S012","CORIS BANK","COR-37224754345",245000,"CNSS-926537999","PRJ000","Actif","Mécanicien","Journalier / temporaire de chantier","1988-07-10","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0211","DADJO","Serge","M","2026-01-21","S004","ECOBANK","ECO-44556286471",260000,"CNSS-902490931","PRJ000","Actif","Assistant(e) comptable","CDD","1994-10-06","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0212","MENSAH","Rachel","F","2026-02-14","S011","BOA","BOA-15429045222",130000,"CNSS-969387919","PRJ007","Actif","Enquêteur social","Journalier / temporaire de chantier","1999-11-14","Togolaise","BEPC / CAP","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0213","MENSAH","Landry","M","2026-02-18","S003","BOA","BOA-18638499692",240000,"CNSS-274825916","PRJ007","Actif","Surveillant de travaux / assistant contrôleur","CDD","1995-12-12","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0214","KATAKPA","Serge","M","2026-02-27","S007","UTB","UTB-53520752098",210000,"CNSS-343026291","PRJ001","Sorti","Laborantin","CDD","1979-01-14","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","2026-09-03","Fin de CDD","Fictif",""],
      ["BCT-2026-0215","AMETEPE","Jérôme","M","2026-02-28","S012","BOA","BOA-19232904714",115000,"CNSS-549232461","PRJ000","Actif","Coursier / planton","Journalier / temporaire de chantier","1996-11-30","Togolaise","Sans diplôme / primaire","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0216","GLOKPOR","Messan","M","2026-03-02","S004","BTD","BTD-32819305962",285000,"CNSS-352800903","PRJ000","Actif","Assistant(e) de direction et secrétariat","CDD","1976-12-31","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0217","SEDDOH","Edwige","F","2026-03-27","S006","BTD","BTD-98413159664",290000,"CNSS-605187172","PRJ006","Actif","Technicien informatique / support","CDD","1989-11-28","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0218","ADOM","Armand","M","2026-04-06","S004","BOA","BOA-91946962424",75000,"—","PRJ000","Sorti","Stagiaire (administration / gestion)","Stage","2002-05-23","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","2026-08-31","Fin de stage","Fictif",""],
      ["BCT-2026-0219","ABALO","Koffi","M","2026-04-19","S011","ORABANK","ORA-65931930579",575000,"CNSS-340984235","PRJ004","Actif","Ingénieur assainissement","CDD","1993-03-28","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0220","ZEKPA","Rachel","F","2026-04-19","S002","UTB","UTB-78762174392",570000,"CNSS-153270103","PRJ009","Actif","Ingénieur génie civil","CDD","1968-03-31","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0221","ADOM","Sefakor","F","2026-04-30","S004","ECOBANK","ECO-99838922620",405000,"CNSS-683393623","PRJ000","Actif","Comptable","CDD","1984-09-21","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0222","ADOTEVI","Romain","M","2026-05-01","S003","BOA","BOA-56650616580",260000,"CNSS-653288793","PRJ008","Actif","Surveillant de travaux / assistant contrôleur","Journalier / temporaire de chantier","2003-05-22","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0223","ATAKPAMA","Koffi","M","2026-05-13","S008","BOA","BOA-67515125461",355000,"CNSS-630025699","PRJ011","Actif","Cartographe","CDD","1988-01-23","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0224","SAMA","Sylvain","M","2026-05-20","S010","BOA","BOA-99695782254",560000,"CNSS-313299097","PRJ007","Actif","Ingénieur bâtiment","CDD","1972-06-28","Togolaise","Bac+3 (Licence)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0225","NABINE","Wenceslas","M","2026-05-21","S008","ORABANK","ORA-51984027789",305000,"CNSS-475761384","PRJ007","Actif","Topographe","CDD","2000-06-30","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0226","AKAKPO","Cyrille","M","2026-06-01","S002","BOA","BOA-68386447817",345000,"CNSS-274253551","PRJ001","Actif","Modélisateur / dessinateur BIM","CDD","1996-08-04","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0227","AMETEPE","Koffi","M","2026-06-03","S002","ECOBANK","ECO-24513601132",615000,"CNSS-486965605","PRJ007","Actif","Ingénieur structures / béton armé","CDD","1977-01-28","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0228","DJATO","Wilfried","M","2026-06-06","S010","UTB","UTB-49135533856",320000,"CNSS-287205678","PRJ007","Actif","Technicien supérieur bâtiment / électricité","CDD","1996-11-29","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0229","ZEKPA","Cyrille","M","2026-06-09","S012","ORABANK","ORA-85524751108",140000,"CNSS-559000045","PRJ000","Actif","Chauffeur","CDD","2003-10-12","Ghanéenne","Baccalauréat","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0230","NASSOU","Armand","M","2026-07-22","S012","BOA","BOA-73001817010",150000,"CNSS-888833050","PRJ000","Actif","Agent de maintenance","Journalier / temporaire de chantier","1999-09-12","Togolaise","BEPC / CAP","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0231","DEGBEY","Urbain","M","2026-08-15","S001","BOA","BOA-69027217332",480000,"CNSS-580580816","PRJ007","Actif","Chargé de mission auprès de la Direction","CDD","1991-07-12","Togolaise","Bac+5 (Master / Ingénieur)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0232","DADJO","Kossi","M","2026-08-17","S007","ECOBANK","ECO-99694280807",295000,"CNSS-327161419","PRJ003","Actif","Technicien de laboratoire","CDD","1973-01-21","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0233","TCHALIM","Basile","M","2026-08-23","S003","BOA","BOA-68959802178",290000,"CNSS-558976032","PRJ007","Actif","Inspecteur de chantier","Journalier / temporaire de chantier","1983-07-21","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0234","KOLANI","Valentin","M","2026-09-02","S005","BTD","BTD-93670330027",270000,"CNSS-571016797","PRJ007","Actif","Assistant(e) RH","CDD","1995-04-25","Togolaise","Bac+2 (BTS / DUT)","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0235","DAOUDA","Ibrahim","M","2026-09-06","S012","BOA","BOA-61665855193",115000,"CNSS-945978630","PRJ000","Actif","Gardien","Journalier / temporaire de chantier","2000-08-27","Togolaise","BEPC / CAP","CNSS TOGO","","","Fictif",""],
      ["BCT-2026-0236","GAGLO","Tchilabalo","M","2026-09-30","S002","ECOBANK","ECO-62219984583",85000,"—","PRJ002","Actif","Stagiaire (ingénierie)","Stage","2005-11-29","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2026-0237","KOUDADJE","Odile","F","2026-10-01","S004","BOA","BOA-23834650262",90000,"—","PRJ000","Actif","Assistant(e) comptable","Stage","2005-02-22","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2026-0238","AZIAGBE","Bakari","M","2026-10-13","S004","BOA","BOA-32254695270",90000,"—","PRJ000","Actif","Archiviste / documentaliste","Stage","2004-07-25","Togolaise","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["BCT-2026-0239","TEKO","Koami","M","2026-10-26","S007","UTB","UTB-18887550575",85000,"—","PRJ003","Actif","Aide-laborantin","Stage","2005-10-25","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2026-0240","TEKO","Yves","M","2026-11-03","S002","BTD","BTD-87193234509",85000,"—","PRJ012","Actif","Stagiaire (ingénierie)","Stage","2002-05-08","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2026-0241","KASSA","Kossivi","M","2026-11-07","S002","BTD","BTD-69428616209",90000,"—","PRJ003","Actif","Stagiaire (ingénierie)","Stage","2004-10-11","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2026-0242","GBADAMASSI","Koffi","M","2026-11-10","S008","UTB","UTB-89631907769",80000,"—","PRJ010","Actif","Géomaticien / analyste SIG","Stage","2005-10-29","Togolaise","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["BCT-2026-0243","AGBANGLA","Enyonam","F","2026-11-20","S005","BOA","BOA-61619267878",85000,"—","PRJ000","Actif","Chargé de recrutement et formation","Stage","2004-01-09","Togolaise","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["BCT-2026-0244","PETCHEZI","Basile","M","2026-12-07","S007","ORABANK","ORA-23653135128",85000,"—","PRJ008","Actif","Technicien de laboratoire","Stage","2003-12-04","Béninoise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["BCT-2026-0245","LOGO","Sylvain","M","2026-12-14","S002","UTB","UTB-62332800600",85000,"—","PRJ007","Actif","Stagiaire (ingénierie)","Stage","1999-01-28","Ghanéenne","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["EXT-2024-0001","ROUBAN","Joël","M","2024-06-28","S003","ECOBANK","ECO-88763198504",480000,"—","PRJ008","Sorti","Contrôleur de travaux","Consultance externe","1960-08-30","Togolaise","Bac+3 (Licence)","AUCUN","2025-07-25","Fin de mission","Fictif",""],
      ["EXT-2025-0002","ADOM","Sylvain","M","2025-03-10","S011","BOA","BOA-43601499625",680000,"—","PRJ003","Sorti","Sociologue","Consultance externe","1975-11-06","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","2026-06-06","Fin de mission","Fictif",""],
      ["EXT-2025-0003","WOLOU","Zacharie","M","2025-03-19","S015","BTD","BTD-71606326009",910000,"—","PRJ003","Sorti","Expert / consultant externe (spécialité à préciser)","Consultance externe","1976-04-19","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","2026-09-29","Fin de mission","Fictif",""],
      ["EXT-2025-0004","TCHANILE","Anselme","M","2025-08-12","S012","—","—",165000,"—","PRJ000","Actif","Agent de sécurité","Intérim / mise à disposition","1979-07-23","Togolaise","BEPC / CAP","AUCUN","","","Fictif",""],
      ["EXT-2025-0005","DOSSEH","Judith","F","2025-08-16","S012","—","—",150000,"—","PRJ000","Actif","Agent d'entretien","Intérim / mise à disposition","1995-11-19","Togolaise","BEPC / CAP","AUCUN","","","Fictif",""],
      ["EXT-2025-0006","AGBANGLA","Mawuli","M","2025-10-08","S003","ORABANK","ORA-70017733369",710000,"—","PRJ006","Actif","Spécialiste HSE / sécurité chantier","Consultance externe","1974-12-03","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["EXT-2025-0007","BAKAI","Tidiane","M","2025-10-11","S003","ORABANK","ORA-82039142349",530000,"—","PRJ007","Actif","Contrôleur de travaux","Consultance externe","1983-11-03","Togolaise","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["EXT-2025-0008","MENSAH","Zacharie","M","2025-10-21","S002","ORABANK","ORA-45713662128",770000,"—","PRJ004","Actif","Architecte","Consultance externe","1972-01-25","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["EXT-2025-0009","TCHANILE","Victor","M","2025-11-01","S012","—","—",165000,"—","PRJ000","Actif","Agent de sécurité","Intérim / mise à disposition","1977-07-12","Togolaise","Baccalauréat","AUCUN","","","Fictif",""],
      ["EXT-2025-0010","AKLASSOU","Carine","F","2025-11-10","S009","ECOBANK","ECO-86881306738",900000,"—","PRJ012","Actif","Ingénieur ouvrages d'art","Consultance externe","1988-08-25","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["EXT-2025-0011","ADJAHO","Josiane","F","2025-12-20","S003","ECOBANK","ECO-35749899546",485000,"—","PRJ010","Actif","Contrôleur de travaux","Consultance externe","1984-09-09","Béninoise","Bac+2 (BTS / DUT)","AUCUN","","","Fictif",""],
      ["EXT-2025-0012","OUEDRAOGO","Adama","M","2025-12-20","S003","CORIS BANK","COR-68440482908",500000,"—","PRJ012","Actif","Contrôleur de travaux","Consultance externe","1980-05-10","Burkinabè","Bac+2 (BTS / DUT)","AUCUN","","","Fictif",""],
      ["EXT-2026-0013","SANVEE","Kadidja","F","2026-02-08","S011","BTD","BTD-57180750042",690000,"—","PRJ009","Actif","Environnementaliste","Consultance externe","1986-04-29","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["EXT-2026-0014","PALANGA","Landry","M","2026-02-14","S011","BTD","BTD-76584626624",790000,"—","PRJ007","Actif","Ingénieur hydrologue / hydrogéologue","Consultance externe","1970-07-11","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["EXT-2026-0015","KONATE","Salif","M","2026-02-27","S003","BOA","BOA-56277591377",565000,"—","PRJ002","Actif","Contrôleur de travaux","Consultance externe","1978-04-03","Ivoirienne","Bac+2 (BTS / DUT)","AUCUN","","","Fictif",""],
      ["EXT-2026-0016","MOREAU","Claire","F","2026-03-10","S003","CORIS BANK","COR-66110619106",530000,"—","PRJ007","Actif","Contrôleur de travaux","Consultance externe","1986-06-03","Française","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["EXT-2026-0017","KEKELI","Aïcha","F","2026-03-18","S008","ORABANK","ORA-87034593379",425000,"—","PRJ007","Actif","Topographe","Consultance externe","1965-07-10","Togolaise","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["EXT-2026-0018","OWUSU","Emmanuel","M","2026-03-26","S015","BTD","BTD-51153340561",920000,"—","PRJ001","Actif","Expert / consultant externe (spécialité à préciser)","Consultance externe","1978-06-24","Ghanéenne","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["EXT-2026-0019","BOATENG","Grace","F","2026-04-08","S003","BOA","BOA-67081982876",700000,"—","PRJ007","Actif","Contrôleur technique de construction","Consultance externe","1983-07-24","Ghanéenne","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["EXT-2026-0020","HOUNSOU","Romuald","M","2026-04-21","S011","UTB","UTB-22888829970",645000,"—","PRJ011","Actif","Sociologue","Consultance externe","1975-04-08","Béninoise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["EXT-2026-0021","KOUMA","Mawuli","M","2026-04-24","S009","UTB","UTB-82712708705",845000,"—","PRJ001","Actif","Ingénieur transport / trafic","Consultance externe","1970-07-21","Togolaise","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["EXT-2026-0022","EDORH","Koami","M","2026-04-29","S003","UTB","UTB-83838942389",565000,"—","PRJ009","Actif","Contrôleur de travaux","Consultance externe","1987-02-25","Togolaise","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["EXT-2026-0023","SODJI","Landry","M","2026-05-01","S015","BTD","BTD-95338081942",1010000,"—","PRJ007","Actif","Expert / consultant externe (spécialité à préciser)","Consultance externe","1965-04-09","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["EXT-2026-0024","YAKPA","Estelle","F","2026-05-12","S012","—","—",150000,"—","PRJ001","Actif","Agent d'entretien","Intérim / mise à disposition","2003-11-28","Togolaise","BEPC / CAP","AUCUN","","","Fictif",""],
      ["EXT-2026-0026","LOGO","Mawuli","M","2026-05-24","S015","UTB","UTB-27492304004",855000,"—","PRJ004","Actif","Expert / consultant externe (spécialité à préciser)","Consultance externe","1969-06-29","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["EXT-2026-0027","KASSA","Désiré","M","2026-05-28","S012","—","—",165000,"—","PRJ000","Actif","Agent de sécurité","Intérim / mise à disposition","1975-06-03","Togolaise","Sans diplôme / primaire","AUCUN","","","Fictif",""],
      ["EXT-2026-0028","DJOBO","Fatoumata","F","2026-06-02","S012","—","—",150000,"—","PRJ000","Actif","Agent d'entretien","Intérim / mise à disposition","1990-12-08","Togolaise","BEPC / CAP","AUCUN","","","Fictif",""],
      ["EXT-2026-0029","LEFEBVRE","Jean-Marc","M","2026-06-02","S011","ORABANK","ORA-15193636667",855000,"—","PRJ004","Actif","Expert en réinstallation (PAR)","Consultance externe","1964-04-10","Française","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["EXT-2026-0030","ADOM","Koami","M","2026-07-06","S010","UTB","UTB-23652096065",815000,"—","PRJ007","Actif","Ingénieur électricien","Consultance externe","1983-03-04","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["EXT-2026-0031","AHADJI","Nestor","M","2026-07-17","S011","ECOBANK","ECO-96132013722",665000,"—","PRJ007","Actif","Spécialiste genre et inclusion","Consultance externe","1970-08-24","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""],
      ["EXT-2026-0032","BATCHA","Raphaël","M","2026-08-05","S003","ORABANK","ORA-23988518946",575000,"—","PRJ006","Actif","Contrôleur de travaux","Consultance externe","1987-05-03","Togolaise","Bac+3 (Licence)","AUCUN","","","Fictif",""],
      ["EXT-2026-0033","DJATO","Bakari","M","2026-09-18","S002","BTD","BTD-32512714244",770000,"—","PRJ012","Actif","Urbaniste / aménagiste","Consultance externe","1979-12-22","Togolaise","Bac+5 (Master / Ingénieur)","AUCUN","","","Fictif",""]
    ]
  },
  "REFERENTIEL_PERSONNEL": {
    "cols": ["N°", "Poste / Fonction communiquée", "Titulaire communiqué", "Famille organisationnelle", "Statut / traitement", "Matricule réel", "Service confirmé", "Classification", "Type contrat", "Date embauche", "Salaire de base", "Régime social", "Observation", "Intégration dans EMPLOYES"],
    "rows": [
      [1,"Directeur Général","Koudjo AKODENYON","Direction générale","Salarié à documenter","BCT-2010-0023","Direction générale","Cadre supérieur","CDI","2010-07-02",1780000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [2,"Directeur Technique","Kodzo AGBOTE","Direction générale","Salarié à documenter","BCT-2017-0086","Direction générale","Cadre supérieur","CDI","2017-11-12",1440000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [3,"Directeur des Ressources Humaines","Yolande AKODENYON","Direction générale","Salarié à documenter","BCT-2017-0081","Direction générale","Cadre supérieur","CDI","2017-02-20",1115000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [4,"Directeur Financier et Comptable","Kodjo EKPE","Direction générale","Salarié à documenter","BCT-2014-0060","Direction générale","Cadre supérieur","CDI","2014-10-19",1255000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [5,"Directeur Stratégies et Développement","Koffi SEGBEDJI","Direction générale","Salarié à documenter","BCT-2012-0038","Direction générale","Cadre supérieur","CDI","2012-06-16",1075000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [6,"Responsable Juridique","Kwami GADAGBE","Direction générale","Salarié à documenter","BCT-2025-0187","Direction générale","Cadre","CDI","2025-08-04",745000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [7,"AEP, Aménagement, Environnement et Sociologie","Essoyodou PIDABI","Départements techniques","Salarié à documenter","BCT-2023-0143","AEP, aménagement, environnement et sociologie","Cadre","CDI","2023-10-14",565000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [8,"AEP, Aménagement, Environnement et Sociologie","Kodjo NAYO","Départements techniques","Salarié à documenter","BCT-2008-0008","AEP, aménagement, environnement et sociologie","Cadre","CDI","2008-12-05",490000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [9,"Division AEP, Aménagement, Environnement et Sociologie","Magla GNAMAH","Départements techniques","Salarié à documenter","BCT-2016-0075","AEP, aménagement, environnement et sociologie","Cadre supérieur","CDI","2016-06-20",855000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [10,"Bâtiments, Électricité et Énergie","DAPAH Y. Audrey","Départements techniques","Salarié à documenter","BCT-2009-0014","Bâtiments, électricité et énergie","Cadre","CDI","2009-08-03",525000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [11,"Topographie – Dessin, Cartographie, SIG, Métré et Prix","AMADOU Zakaryao","Départements techniques","Salarié à documenter","BCT-2011-0034","Topographie, cartographie et SIG","Agent de maîtrise","CDI","2011-09-26",345000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [12,"Topographie – Dessin, Cartographie, SIG, Métré et Prix","AJAVON Ayivi","Départements techniques","Salarié à documenter","BCT-2011-0031","Topographie, cartographie et SIG","Agent de maîtrise","CDI","2011-07-25",345000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [13,"Route – Transport et Ouvrages d'Arts","AMEGAN Kossi","Départements techniques","Salarié à documenter","BCT-2011-0035","Route, transport et ouvrages d'art","Cadre","CDI","2011-10-07",555000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [14,"Route – Transport et Ouvrages d'Arts","TCHASSANTE Ben Djelloun","Départements techniques","Salarié à documenter","BCT-2008-0003","Route, transport et ouvrages d'art","Cadre","CDI","2008-04-19",580000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [15,"Géotechnique","KPANDAN Toï","Départements techniques","Salarié à documenter","BCT-2023-0139","Géotechnique et laboratoire","Cadre","CDI","2023-06-30",560000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [16,"Géotechnique","COMNA Tchendé","Départements techniques","Salarié à documenter","BCT-2020-0113","Géotechnique et laboratoire","Agent de maîtrise","CDI","2020-07-02",345000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [17,"Responsable Succursale CI / Support Administratif","Sonia MELNA","Administration / support","Régime ivoirien à préciser","BCT-2014-0056","Succursale Côte d'Ivoire","Cadre supérieur","CDI","2014-04-18",915000,"CNPS CÔTE D'IVOIRE","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [18,"Logistique et Technologie","Elias NOGBLEVI","Administration / support","Salarié à documenter","BCT-2013-0053","Logistique","Cadre","CDI","2013-11-23",595000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [19,"Assistant(e) Commercial(e) et de Montage des Appels d'Offres","Irène KOMLAN","Administration / support","Salarié à documenter","BCT-2014-0055","Commercial et appels d'offres","Employé","CDI","2014-01-25",320000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [20,"Assistant(e) Comptable et RH","Anne SOGBALE","Administration / support","Salarié à documenter","BCT-2011-0032","Administration et finances","Employé","CDI","2011-08-25",265000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [21,"Assistant(e) Comptable","Melaine LAWSON","Administration / support","Salarié à documenter","BCT-2012-0045","Administration et finances","Employé","CDI","2012-10-13",280000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [22,"Assistant(e) de Direction et Secrétariat","Délali Adzo GAMLI","Administration / support","Salarié à documenter","BCT-2020-0115","Administration et finances","Employé","CDI","2020-08-16",290000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [23,"Assistant(e) de Direction et Secrétariat","Noëllie KPANGO","Administration / support","Salarié à documenter","BCT-2013-0046","Administration et finances","Employé","CDI","2013-03-07",315000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [24,"Assistant(e) de Direction et Secrétariat","DOH M. Adjo","Administration / support","Salarié à documenter","BCT-2020-0118","Administration et finances","Employé","CDI","2020-10-31",295000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [25,"Chef de Section PARC","Ablodévi K. AKOUH","Parc et services généraux","Salarié à documenter","BCT-2017-0083","Parc et services généraux","Agent de maîtrise","CDI","2017-06-13",410000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [26,"Agent de Sécurité","Non précisé","Parc et services généraux","Poste sans titulaire","BCT-2015-0065","Parc et services généraux","Ouvrier / agent d'exécution","CDI","2015-03-12",120000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [27,"Agent de Maintenance","Non précisé","Parc et services généraux","Poste sans titulaire","BCT-2013-0047","Parc et services généraux","Ouvrier / agent d'exécution","CDI","2013-05-26",190000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [28,"Agent d'Entretien","Non précisé","Parc et services généraux","Poste sans titulaire","BCT-2021-0122","Parc et services généraux","Ouvrier / agent d'exécution","CDI","2021-03-02",110000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [29,"Chauffeur","Non précisé","Parc et services généraux","Poste sans titulaire","BCT-2017-0082","Parc et services généraux","Ouvrier / agent d'exécution","CDI","2017-03-08",145000,"CNSS TOGO","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"],
      [30,"Expert / Consultant externe","Non précisé","Intervenants externes","Hors paie salariale","EXT-2026-0025","Intervenants externes","Cadre","Consultance externe","2026-05-14",970000,"À confirmer","Ne pas intégrer en paie avant constitution du dossier","Intégré dans EMPLOYES — dates, salaire et sexe fictifs à confirmer"]
    ]
  },
  "SERVICES": {
    "cols": ["ServiceID", "Libelle", "Famille"],
    "rows": [
      ["S001","Direction générale","Direction"],
      ["S002","Études techniques","Production"],
      ["S003","Contrôle et supervision","Production"],
      ["S004","Administration et finances","Support"],
      ["S005","Ressources humaines","Support"],
      ["S006","Logistique","Support"],
      ["S007","Géotechnique et laboratoire","Production"],
      ["S008","Topographie, cartographie et SIG","Production"],
      ["S009","Route, transport et ouvrages d'art","Production"],
      ["S010","Bâtiments, électricité et énergie","Production"],
      ["S011","AEP, aménagement, environnement et sociologie","Production"],
      ["S012","Parc et services généraux","Support"],
      ["S013","Commercial et appels d'offres","Support"],
      ["S014","Succursale Côte d'Ivoire","Production"],
      ["S015","Intervenants externes","Production"]
    ]
  },
  "FONCTIONS": {
    "cols": ["FonctionID", "Libelle", "FamilleMetiers", "Categorie", "SalaireIndicatif"],
    "rows": [
      ["F001","Directeur général","Direction","Cadre supérieur",1800000],
      ["F002","Directeur technique","Direction","Cadre supérieur",1300000],
      ["F003","Ingénieur génie civil","Études techniques","Cadre",560000],
      ["F004","Technicien supérieur","Études techniques","Agent de maîtrise",340000],
      ["F005","Topographe","Topographie et SIG","Agent de maîtrise",330000],
      ["F006","Comptable","Administration et finances","Agent de maîtrise",360000],
      ["F007","Gestionnaire RH","Ressources humaines","Cadre",450000],
      ["F008","Conducteur de travaux","Contrôle de travaux","Cadre",520000],
      ["F009","Assistant administratif","Administration et finances","Employé",230000],
      ["F010","Chauffeur","Services généraux","Ouvrier / agent d'exécution",140000],
      ["F011","Directeur général adjoint","Direction","Cadre supérieur",1500000],
      ["F012","Directeur des Ressources Humaines","Direction","Cadre supérieur",1050000],
      ["F013","Directeur Financier et Comptable","Direction","Cadre supérieur",1150000],
      ["F014","Directeur Stratégies et Développement","Direction","Cadre supérieur",1150000],
      ["F015","Directeur des Opérations","Direction","Cadre supérieur",1100000],
      ["F016","Responsable Juridique","Direction","Cadre",800000],
      ["F017","Responsable Qualité-Sécurité-Environnement (QSE)","Direction","Cadre",700000],
      ["F018","Responsable Contrôle de gestion","Direction","Cadre",700000],
      ["F019","Conseiller du Directeur général","Direction","Cadre supérieur",900000],
      ["F020","Chargé de mission auprès de la Direction","Direction","Cadre",520000],
      ["F021","Chef de département Études","Études techniques","Cadre supérieur",900000],
      ["F022","Ingénieur structures / béton armé","Études techniques","Cadre",600000],
      ["F023","Ingénieur chiffrage / économiste de la construction","Études techniques","Cadre",560000],
      ["F024","Métreur-vérificateur","Études techniques","Agent de maîtrise",330000],
      ["F025","Architecte","Études techniques","Cadre",580000],
      ["F026","Urbaniste / aménagiste","Études techniques","Cadre",560000],
      ["F027","Ingénieur BIM Manager","Études techniques","Cadre",640000],
      ["F028","Modélisateur / dessinateur BIM","Études techniques","Agent de maîtrise",330000],
      ["F029","Ingénieur planification / ordonnancement","Études techniques","Cadre",540000],
      ["F030","Paysagiste","Études techniques","Cadre",480000],
      ["F031","Architecte d'intérieur","Études techniques","Cadre",480000],
      ["F032","Ingénieur routier","Études techniques","Cadre",600000],
      ["F033","Ingénieur ouvrages d'art","Études techniques","Cadre",620000],
      ["F034","Ingénieur VRD","Études techniques","Cadre",560000],
      ["F035","Ingénieur transport / trafic","Études techniques","Cadre",580000],
      ["F036","Ingénieur bâtiment","Études techniques","Cadre",560000],
      ["F037","Ingénieur électricien","Études techniques","Cadre",580000],
      ["F038","Ingénieur énergie / énergies renouvelables","Études techniques","Cadre",600000],
      ["F039","Ingénieur mécanique / CVC","Études techniques","Cadre",580000],
      ["F040","Technicien supérieur bâtiment / électricité","Études techniques","Agent de maîtrise",340000],
      ["F041","Chef de division AEP – Aménagement – Environnement – Sociologie","Environnement et social","Cadre supérieur",850000],
      ["F042","Ingénieur hydraulicien / AEP","Études techniques","Cadre",600000],
      ["F043","Ingénieur assainissement","Études techniques","Cadre",570000],
      ["F044","Ingénieur hydrologue / hydrogéologue","Études techniques","Cadre",600000],
      ["F045","Environnementaliste","Environnement et social","Cadre",540000],
      ["F046","Sociologue","Environnement et social","Cadre",520000],
      ["F047","Spécialiste genre et inclusion","Environnement et social","Cadre",520000],
      ["F048","Expert en réinstallation (PAR)","Environnement et social","Cadre",600000],
      ["F049","Chargé de sauvegardes environnementales et sociales","Environnement et social","Cadre",500000],
      ["F050","Enquêteur social","Environnement et social","Ouvrier / agent d'exécution",130000],
      ["F051","Ingénieur forestier / écologue","Environnement et social","Cadre",500000],
      ["F052","Spécialiste communication / sensibilisation","Environnement et social","Cadre",450000],
      ["F053","Chef de mission de contrôle","Contrôle de travaux","Cadre supérieur",850000],
      ["F054","Ingénieur résident","Contrôle de travaux","Cadre",700000],
      ["F055","Ingénieur de contrôle","Contrôle de travaux","Cadre",560000],
      ["F056","Contrôleur de travaux","Contrôle de travaux","Agent de maîtrise",380000],
      ["F057","Contrôleur technique de construction","Contrôle de travaux","Cadre",560000],
      ["F058","Inspecteur de chantier","Contrôle de travaux","Agent de maîtrise",330000],
      ["F059","Surveillant de travaux / assistant contrôleur","Contrôle de travaux","Employé",250000],
      ["F060","Spécialiste HSE / sécurité chantier","Contrôle de travaux","Cadre",500000],
      ["F061","Spécialiste qualité","Contrôle de travaux","Cadre",500000],
      ["F062","Chef de brigade topographique","Topographie et SIG","Agent de maîtrise",420000],
      ["F063","Ingénieur géomètre-topographe","Topographie et SIG","Cadre",560000],
      ["F064","Aide-topographe","Topographie et SIG","Ouvrier / agent d'exécution",140000],
      ["F065","Opérateur drone / photogrammètre","Topographie et SIG","Agent de maîtrise",340000],
      ["F066","Cartographe","Topographie et SIG","Agent de maîtrise",350000],
      ["F067","Géomaticien / analyste SIG","Topographie et SIG","Cadre",480000],
      ["F068","Dessinateur-projeteur","Topographie et SIG","Agent de maîtrise",330000],
      ["F069","Calqueur / dessinateur DAO","Topographie et SIG","Employé",240000],
      ["F070","Ingénieur géotechnicien","Géotechnique et laboratoire","Cadre",600000],
      ["F071","Ingénieur géologue","Géotechnique et laboratoire","Cadre",580000],
      ["F072","Chef de laboratoire","Géotechnique et laboratoire","Cadre",560000],
      ["F073","Technicien de laboratoire","Géotechnique et laboratoire","Agent de maîtrise",320000],
      ["F074","Laborantin","Géotechnique et laboratoire","Employé",220000],
      ["F075","Aide-laborantin","Géotechnique et laboratoire","Ouvrier / agent d'exécution",130000],
      ["F076","Sondeur / chef de sondage","Géotechnique et laboratoire","Agent de maîtrise",300000],
      ["F077","Chef comptable","Administration et finances","Cadre",650000],
      ["F078","Assistant(e) comptable","Administration et finances","Employé",260000],
      ["F079","Assistant(e) comptable et RH","Administration et finances","Employé",270000],
      ["F080","Gestionnaire de paie","Ressources humaines","Agent de maîtrise",380000],
      ["F081","Trésorier / caissier","Administration et finances","Agent de maîtrise",330000],
      ["F082","Assistant(e) de direction et secrétariat","Administration et finances","Employé",290000],
      ["F083","Secrétaire / agent administratif","Administration et finances","Employé",230000],
      ["F084","Standardiste / réceptionniste","Administration et finances","Employé",200000],
      ["F085","Archiviste / documentaliste","Administration et finances","Employé",230000],
      ["F086","Juriste","Administration et finances","Cadre",520000],
      ["F087","Chargé de marchés / contrats","Administration et finances","Cadre",480000],
      ["F088","Assistant(e) RH","Ressources humaines","Employé",260000],
      ["F089","Chargé de recrutement et formation","Ressources humaines","Cadre",450000],
      ["F090","Responsable commercial(e)","Commercial et communication","Cadre",800000],
      ["F091","Chargé d'affaires","Commercial et communication","Cadre",560000],
      ["F092","Assistant(e) commercial(e) et montage des appels d'offres","Commercial et communication","Employé",300000],
      ["F093","Chargé de veille et appels d'offres","Commercial et communication","Agent de maîtrise",360000],
      ["F094","Responsable communication et marketing","Commercial et communication","Cadre",600000],
      ["F095","Infographiste / webmaster","Commercial et communication","Agent de maîtrise",320000],
      ["F096","Responsable logistique et systèmes d'information","Logistique et SI","Cadre",650000],
      ["F097","Administrateur systèmes et réseaux","Logistique et SI","Cadre",520000],
      ["F098","Technicien informatique / support","Logistique et SI","Agent de maîtrise",300000],
      ["F099","Développeur / analyste applicatif","Logistique et SI","Cadre",480000],
      ["F100","Responsable des achats","Logistique et SI","Cadre",560000],
      ["F101","Magasinier","Logistique et SI","Employé",210000],
      ["F102","Chef de section Parc","Services généraux","Agent de maîtrise",420000],
      ["F103","Mécanicien","Services généraux","Agent de maîtrise",260000],
      ["F104","Agent de maintenance","Services généraux","Ouvrier / agent d'exécution",170000],
      ["F105","Agent de sécurité","Services généraux","Ouvrier / agent d'exécution",120000],
      ["F106","Agent d'entretien","Services généraux","Ouvrier / agent d'exécution",100000],
      ["F107","Coursier / planton","Services généraux","Ouvrier / agent d'exécution",110000],
      ["F108","Gardien","Services généraux","Ouvrier / agent d'exécution",110000],
      ["F109","Responsable de succursale","Succursale","Cadre supérieur",950000],
      ["F110","Chargé d'affaires succursale","Succursale","Cadre",560000],
      ["F111","Expert / consultant externe (spécialité à préciser)","Consultance","Cadre",700000],
      ["F112","Consultant interne senior","Consultance","Cadre",800000],
      ["F113","Stagiaire (ingénierie)","Formation","Stagiaire / apprenti",80000],
      ["F114","Stagiaire (administration / gestion)","Formation","Stagiaire / apprenti",70000],
      ["F115","Alternant / apprenti","Formation","Stagiaire / apprenti",90000]
    ]
  },
  "HIERARCHIE": {
    "cols": ["ID", "Poste", "Titulaire", "Service / famille", "Supérieur hiérarchique", "Date d'effet", "Statut de rattachement", "Commentaire"],
    "rows": [
      ["ORG-001","Directeur Général","Koudjo AKODENYON","Direction générale","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-002","Directeur Technique","Kodzo AGBOTE","Direction générale","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-003","Directeur des Ressources Humaines","Yolande AKODENYON","Direction générale","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-004","Directeur Financier et Comptable","Kodjo EKPE","Direction générale","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-005","Directeur Stratégies et Développement","Koffi SEGBEDJI","Direction générale","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-006","Responsable Juridique","Kwami GADAGBE","Direction générale","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-007","AEP, Aménagement, Environnement et Sociologie","Essoyodou PIDABI","Départements techniques","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-008","AEP, Aménagement, Environnement et Sociologie","Kodjo NAYO","Départements techniques","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-009","Division AEP, Aménagement, Environnement et Sociologie","Magla GNAMAH","Départements techniques","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-010","Bâtiments, Électricité et Énergie","DAPAH Y. Audrey","Départements techniques","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-011","Topographie – Dessin, Cartographie, SIG, Métré et Prix","AMADOU Zakaryao","Départements techniques","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-012","Topographie – Dessin, Cartographie, SIG, Métré et Prix","AJAVON Ayivi","Départements techniques","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-013","Route – Transport et Ouvrages d'Arts","AMEGAN Kossi","Départements techniques","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-014","Route – Transport et Ouvrages d'Arts","TCHASSANTE Ben Djelloun","Départements techniques","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-015","Géotechnique","KPANDAN Toï","Départements techniques","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-016","Géotechnique","COMNA Tchendé","Départements techniques","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-017","Responsable Succursale CI / Support Administratif","Sonia MELNA","Administration / support","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-018","Logistique et Technologie","Elias NOGBLEVI","Administration / support","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-019","Assistant(e) Commercial(e) et de Montage des Appels d'Offres","Irène KOMLAN","Administration / support","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-020","Assistant(e) Comptable et RH","Anne SOGBALE","Administration / support","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-021","Assistant(e) Comptable","Melaine LAWSON","Administration / support","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-022","Assistant(e) de Direction et Secrétariat","Délali Adzo GAMLI","Administration / support","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-023","Assistant(e) de Direction et Secrétariat","Noëllie KPANGO","Administration / support","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-024","Assistant(e) de Direction et Secrétariat","DOH M. Adjo","Administration / support","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-025","Chef de Section PARC","Ablodévi K. AKOUH","Parc et services généraux","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-026","Agent de Sécurité","Non précisé","Parc et services généraux","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-027","Agent de Maintenance","Non précisé","Parc et services généraux","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-028","Agent d'Entretien","Non précisé","Parc et services généraux","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-029","Chauffeur","Non précisé","Parc et services généraux","","","À confirmer","Rattachement non communiqué : ne pas inventer"],
      ["ORG-030","Expert / Consultant externe","Non précisé","Intervenants externes","","","À confirmer","Rattachement non communiqué : ne pas inventer"]
    ]
  },
  "CONTRATS": {
    "cols": ["ContratID", "Matricule", "TypeContrat", "DateSignature", "DateDebut", "DateFin", "DureeEssaiJours", "Poste", "SalaireBrutMensuel", "LieuTravail", "Statut", "DateAlerteJours", "LienDocument", "Commentaire"],
    "rows": [
      ["CTR-BCT-2010-0023","BCT-2010-0023","CDI","2010-06-26","2010-07-02","",120,"Directeur général",1780000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2017-0086","BCT-2017-0086","CDI","2017-11-02","2017-11-12","",120,"Directeur technique",1440000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2017-0081","BCT-2017-0081","CDI","2017-02-10","2017-02-20","",120,"Directeur des Ressources Humaines",1115000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2014-0060","BCT-2014-0060","CDI","2014-10-11","2014-10-19","",120,"Directeur Financier et Comptable",1255000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2012-0038","BCT-2012-0038","CDI","2012-06-09","2012-06-16","",120,"Directeur Stratégies et Développement",1075000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2025-0187","BCT-2025-0187","CDI","2025-07-27","2025-08-04","",120,"Responsable Juridique",745000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2023-0143","BCT-2023-0143","CDI","2023-10-11","2023-10-14","",120,"Ingénieur hydraulicien / AEP",565000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2008-0008","BCT-2008-0008","CDI","2008-11-25","2008-12-05","",120,"Environnementaliste",490000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2016-0075","BCT-2016-0075","CDI","2016-06-11","2016-06-20","",120,"Chef de division AEP – Aménagement – Environnement – Sociologie",855000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2009-0014","BCT-2009-0014","CDI","2009-07-27","2009-08-03","",120,"Ingénieur bâtiment",525000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2011-0034","BCT-2011-0034","CDI","2011-09-22","2011-09-26","",90,"Topographe",345000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2011-0031","BCT-2011-0031","CDI","2011-07-21","2011-07-25","",90,"Dessinateur-projeteur",345000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2011-0035","BCT-2011-0035","CDI","2011-10-03","2011-10-07","",120,"Ingénieur routier",555000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2008-0003","BCT-2008-0003","CDI","2008-04-16","2008-04-19","",120,"Ingénieur ouvrages d'art",580000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2023-0139","BCT-2023-0139","CDI","2023-06-22","2023-06-30","",120,"Ingénieur géotechnicien",560000,"Chantier / terrain","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2020-0113","BCT-2020-0113","CDI","2020-06-25","2020-07-02","",90,"Technicien de laboratoire",345000,"Chantier / terrain","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2014-0056","BCT-2014-0056","CDI","2014-04-12","2014-04-18","",120,"Responsable de succursale",915000,"Abidjan","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2013-0053","BCT-2013-0053","CDI","2013-11-16","2013-11-23","",120,"Responsable logistique et systèmes d'information",595000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2014-0055","BCT-2014-0055","CDI","2014-01-20","2014-01-25","",90,"Assistant(e) commercial(e) et montage des appels d'offres",320000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2011-0032","BCT-2011-0032","CDI","2011-08-16","2011-08-25","",90,"Assistant(e) comptable et RH",265000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2012-0045","BCT-2012-0045","CDI","2012-10-10","2012-10-13","",90,"Assistant(e) comptable",280000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2020-0115","BCT-2020-0115","CDI","2020-08-08","2020-08-16","",90,"Assistant(e) de direction et secrétariat",290000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2013-0046","BCT-2013-0046","CDI","2013-03-02","2013-03-07","",90,"Assistant(e) de direction et secrétariat",315000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2020-0118","BCT-2020-0118","CDI","2020-10-27","2020-10-31","",90,"Assistant(e) de direction et secrétariat",295000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2017-0083","BCT-2017-0083","CDI","2017-06-06","2017-06-13","",90,"Chef de section Parc",410000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2015-0065","BCT-2015-0065","CDI","2015-03-02","2015-03-12","",90,"Agent de sécurité",120000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2013-0047","BCT-2013-0047","CDI","2013-05-22","2013-05-26","",90,"Agent de maintenance",190000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2021-0122","BCT-2021-0122","CDI","2021-02-20","2021-03-02","",90,"Agent d'entretien",110000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2017-0082","BCT-2017-0082","CDI","2017-03-03","2017-03-08","",90,"Chauffeur",145000,"Lomé — siège","En cours",30,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-EXT-2026-0025","EXT-2026-0025","Consultance externe","2026-05-11","2026-05-14","2027-05-29",0,"Expert / consultant externe (spécialité à préciser)",970000,"Lomé — siège","En cours",15,"","Contrat à documenter — noms issus du référentiel"],
      ["CTR-BCT-2008-0001","BCT-2008-0001","CDI","2008-01-15","2008-01-25","",120,"Ingénieur génie civil",585000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2008-0002","BCT-2008-0002","CDI","2008-03-11","2008-03-18","",120,"Ingénieur génie civil",615000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2008-0004","BCT-2008-0004","CDI","2008-07-29","2008-08-04","",120,"Ingénieur routier",565000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2008-0005","BCT-2008-0005","CDI","2008-08-02","2008-08-11","",120,"Ingénieur de contrôle",540000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2008-0006","BCT-2008-0006","CDI","2008-11-04","2008-11-09","",90,"Comptable",380000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2008-0007","BCT-2008-0007","CDI","2008-11-22","2008-12-02","",90,"Trésorier / caissier",305000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2009-0009","BCT-2009-0009","CDI","2009-03-03","2009-03-07","",120,"Ingénieur résident",760000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2009-0010","BCT-2009-0010","CDI","2009-03-13","2009-03-21","",120,"Ingénieur ouvrages d'art",690000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2009-0011","BCT-2009-0011","CDI","2009-04-07","2009-04-14","",120,"Chef de mission de contrôle",860000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2009-0012","BCT-2009-0012","CDI","2009-06-03","2009-06-07","",120,"Chef de mission de contrôle",785000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2009-0013","BCT-2009-0013","CDI","2009-06-16","2009-06-20","",90,"Dessinateur-projeteur",335000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2009-0015","BCT-2009-0015","CDI","2009-09-02","2009-09-05","",120,"Juriste",495000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2009-0016","BCT-2009-0016","CDI","2009-09-26","2009-09-29","",120,"Ingénieur VRD",625000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2009-0017","BCT-2009-0017","CDI","2009-10-04","2009-10-14","",90,"Inspecteur de chantier",325000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2009-0018","BCT-2009-0018","CDI","2009-10-11","2009-10-18","",90,"Chef de brigade topographique",415000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2009-0019","BCT-2009-0019","CDI","2009-11-18","2009-11-21","",90,"Contrôleur de travaux",380000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2010-0020","BCT-2010-0020","CDI","2010-03-12","2010-03-16","",120,"Ingénieur hydraulicien / AEP",655000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2010-0021","BCT-2010-0021","CDI","2010-04-30","2010-05-10","",90,"Technicien informatique / support",305000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2010-0022","BCT-2010-0022","CDI","2010-06-02","2010-06-11","",120,"Ingénieur structures / béton armé",565000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2010-0024","BCT-2010-0024","CDI","2010-08-23","2010-08-27","",120,"Ingénieur génie civil",560000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2011-0025","BCT-2011-0025","CDI","2010-12-29","2011-01-08","",90,"Contrôleur de travaux",420000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2011-0026","BCT-2011-0026","CDI","2011-04-02","2011-04-11","",90,"Technicien supérieur bâtiment / électricité",320000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2011-0027","BCT-2011-0027","CDI","2011-04-09","2011-04-18","",120,"Chargé d'affaires",620000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2011-0028","BCT-2011-0028","CDI","2011-04-14","2011-04-24","",120,"Ingénieur chiffrage / économiste de la construction",570000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2011-0029","BCT-2011-0029","CDI","2011-05-14","2011-05-22","",120,"Chef de laboratoire",535000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2011-0030","BCT-2011-0030","CDI","2011-07-04","2011-07-12","",90,"Agent d'entretien",90000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2011-0033","BCT-2011-0033","CDI","2011-09-10","2011-09-13","",90,"Dessinateur-projeteur",305000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2011-0036","BCT-2011-0036","CDI","2011-10-12","2011-10-15","",120,"Ingénieur structures / béton armé",560000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2012-0037","BCT-2012-0037","CDI","2012-03-18","2012-03-26","",120,"Responsable communication et marketing",540000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2012-0039","BCT-2012-0039","CDI","2012-07-01","2012-07-08","",120,"Géomaticien / analyste SIG",470000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2012-0040","BCT-2012-0040","CDI","2012-07-02","2012-07-11","",120,"Architecte",575000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2012-0041","BCT-2012-0041","CDI","2012-07-29","2012-08-03","",120,"Chef de département Études",830000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2012-0042","BCT-2012-0042","CDI","2012-09-08","2012-09-15","",120,"Ingénieur VRD",540000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2012-0043","BCT-2012-0043","CDI","2012-09-21","2012-10-01","",90,"Sondeur / chef de sondage",270000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2012-0044","BCT-2012-0044","CDI","2012-09-30","2012-10-09","",90,"Gestionnaire de paie",390000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2013-0048","BCT-2013-0048","CDI","2013-08-03","2013-08-06","",90,"Magasinier",195000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2013-0049","BCT-2013-0049","CDI","2013-07-30","2013-08-06","",90,"Archiviste / documentaliste",240000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2013-0050","BCT-2013-0050","CDI","2013-08-12","2013-08-22","",120,"Ingénieur structures / béton armé",655000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2013-0051","BCT-2013-0051","CDI","2013-08-25","2013-09-02","",120,"Responsable Qualité-Sécurité-Environnement (QSE)",740000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2013-0052","BCT-2013-0052","CDI","2013-10-23","2013-11-02","",120,"Ingénieur géotechnicien",645000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2013-0054","BCT-2013-0054","CDI","2013-11-16","2013-11-24","",90,"Technicien de laboratoire",315000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2014-0057","BCT-2014-0057","CDI","2014-05-19","2014-05-26","",120,"Ingénieur de contrôle",595000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2014-0058","BCT-2014-0058","CDI","2014-08-13","2014-08-22","",90,"Assistant(e) de direction et secrétariat",290000,"Abidjan","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2014-0059","BCT-2014-0059","CDI","2014-08-30","2014-09-04","",120,"Spécialiste HSE / sécurité chantier",480000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2014-0061","BCT-2014-0061","CDI","2014-10-10","2014-10-20","",120,"Ingénieur électricien",530000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2014-0062","BCT-2014-0062","CDI","2014-10-18","2014-10-23","",120,"Chef de département Études",955000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2014-0063","BCT-2014-0063","CDI","2014-11-29","2014-12-03","",120,"Ingénieur structures / béton armé",545000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2015-0064","BCT-2015-0064","CDI","2015-01-07","2015-01-17","",120,"Directeur des Opérations",1135000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2015-0066","BCT-2015-0066","CDI","2015-03-21","2015-03-25","",90,"Opérateur drone / photogrammètre",315000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2015-0067","BCT-2015-0067","CDI","2015-03-20","2015-03-29","",90,"Secrétaire / agent administratif",235000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2015-0068","BCT-2015-0068","CDI","2015-04-17","2015-04-23","",120,"Chargé de marchés / contrats",445000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2015-0069","BCT-2015-0069","CDI","2015-05-25","2015-05-30","",120,"Chef de mission de contrôle",850000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2015-0070","BCT-2015-0070","CDI","2015-07-10","2015-07-14","",120,"Ingénieur bâtiment",520000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2015-0071","BCT-2015-0071","CDI","2015-07-12","2015-07-19","",90,"Chauffeur",155000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2015-0072","BCT-2015-0072","CDI","2015-07-12","2015-07-22","",120,"Ingénieur hydraulicien / AEP",565000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2016-0073","BCT-2016-0073","CDI","2015-12-30","2016-01-08","",90,"Contrôleur de travaux",390000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2016-0074","BCT-2016-0074","CDI","2016-04-16","2016-04-25","",120,"Directeur général adjoint",1375000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2016-0076","BCT-2016-0076","CDI","2016-06-25","2016-06-28","",120,"Chargé de recrutement et formation",490000,"Lomé — siège","Suspendu",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2016-0077","BCT-2016-0077","CDI","2016-08-11","2016-08-14","",120,"Responsable Contrôle de gestion",770000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2016-0078","BCT-2016-0078","CDI","2016-10-02","2016-10-08","",120,"Chef comptable",670000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2016-0079","BCT-2016-0079","CDI","2016-11-22","2016-11-30","",90,"Chauffeur",130000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2016-0080","BCT-2016-0080","CDI","2016-12-01","2016-12-06","",120,"Chargé de marchés / contrats",435000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2017-0084","BCT-2017-0084","CDI","2017-07-04","2017-07-09","",120,"Chargé de sauvegardes environnementales et sociales",510000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2017-0085","BCT-2017-0085","CDI","2017-09-06","2017-09-15","",90,"Comptable",350000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2017-0087","BCT-2017-0087","CDI","2017-11-25","2017-12-05","",120,"Sociologue",475000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2017-0088","BCT-2017-0088","CDI","2017-12-13","2017-12-21","",120,"Ingénieur résident",780000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2018-0089","BCT-2018-0089","Consultance interne","2018-05-19","2018-05-22","2027-12-30",90,"Sociologue",585000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2018-0090","BCT-2018-0090","CDI","2018-05-25","2018-06-03","",120,"Chargé d'affaires succursale",625000,"Abidjan","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2018-0091","BCT-2018-0091","CDI","2018-07-19","2018-07-29","",90,"Laborantin",220000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2018-0092","BCT-2018-0092","CDI","2018-07-31","2018-08-08","",120,"Ingénieur génie civil",540000,"Abidjan","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2018-0093","BCT-2018-0093","CDI","2018-09-02","2018-09-05","",120,"Responsable commercial(e)",765000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2018-0094","BCT-2018-0094","CDI","2018-09-08","2018-09-15","",120,"Ingénieur mécanique / CVC",640000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2018-0095","BCT-2018-0095","CDI","2018-09-14","2018-09-17","",90,"Métreur-vérificateur",340000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0096","BCT-2019-0096","CDI","2019-02-14","2019-02-19","",90,"Assistant(e) RH",285000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0097","BCT-2019-0097","Consultance interne","2019-02-21","2019-02-25","2028-12-30",90,"Ingénieur géotechnicien",735000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0098","BCT-2019-0098","CDI","2019-02-22","2019-02-27","",120,"Contrôleur technique de construction",510000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0099","BCT-2019-0099","CDI","2019-03-01","2019-03-11","",120,"Environnementaliste",500000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0100","BCT-2019-0100","Consultance interne","2019-03-13","2019-03-20","2027-12-30",90,"Ingénieur génie civil",645000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0101","BCT-2019-0101","CDI","2019-03-26","2019-04-01","",90,"Agent de sécurité",135000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0102","BCT-2019-0102","CDI","2019-03-27","2019-04-03","",120,"Ingénieur énergie / énergies renouvelables",635000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0103","BCT-2019-0103","CDI","2019-03-30","2019-04-09","",120,"Chargé d'affaires",610000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0104","BCT-2019-0104","CDI","2019-07-28","2019-07-31","",120,"Architecte",575000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0105","BCT-2019-0105","CDI","2019-08-04","2019-08-12","",120,"Ingénieur bâtiment",510000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0106","BCT-2019-0106","CDI","2019-08-11","2019-08-17","",90,"Assistant(e) comptable",240000,"Lomé — siège","Suspendu",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0107","BCT-2019-0107","CDI","2019-08-26","2019-09-05","",90,"Chef de brigade topographique",425000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0108","BCT-2019-0108","CDI","2019-11-07","2019-11-16","",90,"Topographe",360000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2019-0109","BCT-2019-0109","CDI","2019-11-25","2019-12-01","",120,"Responsable Qualité-Sécurité-Environnement (QSE)",680000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2020-0110","BCT-2020-0110","Consultance interne","2020-01-25","2020-01-28","2027-12-30",90,"Ingénieur géomètre-topographe",665000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2020-0111","BCT-2020-0111","Consultance interne","2020-04-15","2020-04-24","2028-06-30",90,"Ingénieur structures / béton armé",660000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2020-0112","BCT-2020-0112","CDI","2020-05-27","2020-06-03","",120,"Expert en réinstallation (PAR)",630000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2020-0114","BCT-2020-0114","CDI","2020-07-14","2020-07-24","",120,"Ingénieur géomètre-topographe",600000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2020-0116","BCT-2020-0116","Consultance interne","2020-09-12","2020-09-21","2028-06-30",90,"Conseiller du Directeur général",1080000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2020-0117","BCT-2020-0117","Consultance interne","2020-10-18","2020-10-24","2028-12-30",90,"Développeur / analyste applicatif",500000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2020-0119","BCT-2020-0119","CDI","2020-11-05","2020-11-10","",90,"Assistant(e) de direction et secrétariat",300000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2021-0120","BCT-2021-0120","CDI","2021-01-21","2021-01-24","",90,"Standardiste / réceptionniste",195000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2021-0121","BCT-2021-0121","CDI","2021-02-18","2021-02-21","",120,"Ingénieur hydraulicien / AEP",670000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2021-0123","BCT-2021-0123","CDI","2021-03-23","2021-03-29","",120,"Ingénieur assainissement",610000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2021-0124","BCT-2021-0124","CDI","2021-06-29","2021-07-04","",120,"Développeur / analyste applicatif",530000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2021-0125","BCT-2021-0125","CDI","2021-07-11","2021-07-21","",90,"Assistant(e) comptable",265000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2021-0126","BCT-2021-0126","CDI","2021-09-06","2021-09-15","",120,"Ingénieur chiffrage / économiste de la construction",590000,"Lomé — siège","Suspendu",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2021-0127","BCT-2021-0127","Consultance interne","2021-09-10","2021-09-19","2026-12-07",90,"Ingénieur résident",820000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2021-0128","BCT-2021-0128","CDI","2021-10-26","2021-11-05","",120,"Ingénieur routier",600000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2021-0129","BCT-2021-0129","CDI","2021-11-28","2021-12-06","",120,"Chargé de marchés / contrats",435000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2022-0130","BCT-2022-0130","CDI","2022-05-26","2022-05-29","",90,"Topographe",310000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2022-0131","BCT-2022-0131","Consultance interne","2022-06-09","2022-06-15","2027-06-30",90,"Ingénieur hydraulicien / AEP",735000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2022-0132","BCT-2022-0132","CDI","2022-09-13","2022-09-22","",90,"Assistant(e) de direction et secrétariat",320000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2022-0133","BCT-2022-0133","CDI","2022-10-04","2022-10-14","",120,"Chargé de mission auprès de la Direction",485000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2022-0134","BCT-2022-0134","CDI","2022-11-11","2022-11-21","",90,"Mécanicien",280000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2023-0135","BCT-2023-0135","CDI","2023-03-26","2023-04-04","",90,"Laborantin",215000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2023-0136","BCT-2023-0136","CDI","2023-05-04","2023-05-07","",90,"Modélisateur / dessinateur BIM",315000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2023-0137","BCT-2023-0137","CDI","2023-05-16","2023-05-21","",90,"Sondeur / chef de sondage",330000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2023-0138","BCT-2023-0138","CDI","2023-05-18","2023-05-25","",90,"Gardien",115000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2023-0140","BCT-2023-0140","Consultance interne","2023-07-05","2023-07-12","2027-02-22",90,"Environnementaliste",630000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2023-0141","BCT-2023-0141","CDI","2023-07-31","2023-08-09","",90,"Assistant(e) commercial(e) et montage des appels d'offres",305000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2023-0142","BCT-2023-0142","CDI","2023-09-10","2023-09-18","",120,"Spécialiste HSE / sécurité chantier",475000,"Chantier / terrain","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2023-0144","BCT-2023-0144","Stage","2023-10-06","2023-10-14","2024-02-26",0,"Stagiaire (administration / gestion)",75000,"Lomé — siège","Terminé",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2023-0145","BCT-2023-0145","CDI","2023-11-05","2023-11-10","",120,"Administrateur systèmes et réseaux",495000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0146","BCT-2024-0146","CDI","2024-01-08","2024-01-13","",120,"Ingénieur de contrôle",605000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0147","BCT-2024-0147","CDI","2024-01-16","2024-01-24","",120,"Environnementaliste",590000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0148","BCT-2024-0148","CDI","2024-01-17","2024-01-25","",90,"Agent de maintenance",165000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0149","BCT-2024-0149","CDD","2024-01-28","2024-02-05","2025-02-13",30,"Sondeur / chef de sondage",280000,"Chantier / terrain","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0150","BCT-2024-0150","Consultance interne","2024-03-02","2024-03-11","2028-06-30",90,"Administrateur systèmes et réseaux",590000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0151","BCT-2024-0151","CDI","2024-03-29","2024-04-08","",120,"Ingénieur résident",775000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0152","BCT-2024-0152","CDD","2024-04-12","2024-04-19","2025-10-12",30,"Topographe",345000,"Chantier / terrain","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0153","BCT-2024-0153","CDI","2024-05-01","2024-05-11","",120,"Ingénieur génie civil",585000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0154","BCT-2024-0154","CDD","2024-05-10","2024-05-13","2025-11-13",30,"Assistant(e) comptable et RH",270000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0155","BCT-2024-0155","CDI","2024-06-13","2024-06-23","",120,"Ingénieur hydraulicien / AEP",580000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0156","BCT-2024-0156","CDI","2024-07-12","2024-07-17","",120,"Responsable des achats",590000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0157","BCT-2024-0157","Stage","2024-07-25","2024-08-02","2025-01-25",0,"Stagiaire (ingénierie)",80000,"Lomé — siège","Terminé",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0158","BCT-2024-0158","CDI","2024-08-08","2024-08-18","",90,"Technicien de laboratoire",345000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0159","BCT-2024-0159","Journalier / temporaire de chantier","2024-08-23","2024-08-31","2026-03-30",0,"Aide-topographe",130000,"Chantier / terrain","Terminé",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0160","BCT-2024-0160","CDI","2024-09-08","2024-09-18","",120,"Ingénieur transport / trafic",560000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0161","BCT-2024-0161","CDD","2024-09-30","2024-10-03","2025-07-09",30,"Responsable logistique et systèmes d'information",695000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0162","BCT-2024-0162","CDD","2024-11-02","2024-11-07","2025-10-28",30,"Responsable des achats",620000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0163","BCT-2024-0163","Stage","2024-11-01","2024-11-11","2025-04-15",0,"Stagiaire (administration / gestion)",75000,"Lomé — siège","Terminé",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2024-0164","BCT-2024-0164","Consultance interne","2024-12-24","2024-12-29","2027-06-30",90,"Architecte",650000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0165","BCT-2025-0165","Consultance interne","2025-01-07","2025-01-13","2027-06-30",90,"Ingénieur énergie / énergies renouvelables",735000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0166","BCT-2025-0166","CDI","2025-01-15","2025-01-21","",90,"Assistant administratif",210000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0167","BCT-2025-0167","CDD","2025-01-20","2025-01-24","2026-07-14",30,"Ingénieur planification / ordonnancement",590000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0168","BCT-2025-0168","CDD","2025-01-24","2025-01-31","2025-08-09",30,"Administrateur systèmes et réseaux",490000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0169","BCT-2025-0169","CDD","2025-02-02","2025-02-12","2026-02-08",30,"Chargé de recrutement et formation",430000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0170","BCT-2025-0170","CDD","2025-02-17","2025-02-25","2026-08-12",30,"Standardiste / réceptionniste",200000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0171","BCT-2025-0171","Consultance interne","2025-02-26","2025-03-02","2027-06-30",90,"Ingénieur routier",750000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0172","BCT-2025-0172","CDI","2025-02-28","2025-03-07","",90,"Chauffeur",135000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0173","BCT-2025-0173","Journalier / temporaire de chantier","2025-03-13","2025-03-17","2027-08-20",0,"Magasinier",185000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0174","BCT-2025-0174","CDI","2025-03-12","2025-03-19","",120,"Contrôleur technique de construction",615000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0175","BCT-2025-0175","CDI","2025-03-19","2025-03-23","",120,"Responsable des achats",505000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0176","BCT-2025-0176","CDD","2025-04-13","2025-04-22","2027-03-23",30,"Ingénieur génie civil",545000,"Abidjan","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0177","BCT-2025-0177","CDI","2025-05-27","2025-05-30","",90,"Métreur-vérificateur",335000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0178","BCT-2025-0178","CDD","2025-05-31","2025-06-03","2026-11-25",30,"Coursier / planton",105000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0179","BCT-2025-0179","Journalier / temporaire de chantier","2025-06-03","2025-06-13","2026-05-06",0,"Enquêteur social",110000,"Lomé — siège","Terminé",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0180","BCT-2025-0180","Journalier / temporaire de chantier","2025-06-12","2025-06-22","2027-10-09",0,"Aide-laborantin",125000,"Chantier / terrain","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0181","BCT-2025-0181","Journalier / temporaire de chantier","2025-06-26","2025-06-29","2027-10-15",0,"Aide-topographe",120000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0182","BCT-2025-0182","CDD","2025-06-19","2025-06-29","2026-12-21",30,"Ingénieur routier",550000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0183","BCT-2025-0183","CDD","2025-06-29","2025-07-04","2026-12-26",30,"Contrôleur de travaux",370000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0184","BCT-2025-0184","CDI","2025-07-12","2025-07-17","",120,"Urbaniste / aménagiste",545000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0185","BCT-2025-0185","CDD","2025-07-19","2025-07-26","2026-07-20",30,"Gestionnaire RH",480000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0186","BCT-2025-0186","CDD","2025-07-20","2025-07-30","2027-03-22",30,"Surveillant de travaux / assistant contrôleur",240000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0188","BCT-2025-0188","CDI","2025-08-05","2025-08-12","",120,"Ingénieur BIM Manager",640000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0189","BCT-2025-0189","CDD","2025-08-13","2025-08-16","2027-02-07",30,"Infographiste / webmaster",355000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0190","BCT-2025-0190","CDD","2025-09-16","2025-09-25","2027-05-18",30,"Chargé de sauvegardes environnementales et sociales",475000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0191","BCT-2025-0191","CDD","2025-09-19","2025-09-29","2027-08-30",30,"Aide-topographe",155000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0192","BCT-2025-0192","Journalier / temporaire de chantier","2025-10-14","2025-10-19","2027-07-14",0,"Aide-topographe",120000,"Chantier / terrain","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0193","BCT-2025-0193","CDD","2025-10-15","2025-10-20","2027-06-12",30,"Secrétaire / agent administratif",245000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0194","BCT-2025-0194","CDD","2025-10-17","2025-10-20","2027-01-13",30,"Chargé d'affaires",615000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0195","BCT-2025-0195","Journalier / temporaire de chantier","2025-10-26","2025-10-29","2027-04-28",0,"Surveillant de travaux / assistant contrôleur",265000,"Chantier / terrain","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0196","BCT-2025-0196","Alternance","2025-10-25","2025-11-04","2027-11-04",30,"Technicien supérieur bâtiment / électricité",90000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0197","BCT-2025-0197","Journalier / temporaire de chantier","2025-11-04","2025-11-08","2027-12-26",0,"Sondeur / chef de sondage",275000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0198","BCT-2025-0198","CDD","2025-11-12","2025-11-17","2026-11-17",30,"Ingénieur hydraulicien / AEP",595000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0199","BCT-2025-0199","Alternance","2025-11-13","2025-11-22","2027-11-22",30,"Dessinateur-projeteur",90000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0200","BCT-2025-0200","CDD","2025-11-29","2025-12-03","2027-05-27",30,"Chauffeur",140000,"Abidjan","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0201","BCT-2025-0201","CDI","2025-11-26","2025-12-04","",90,"Cartographe",380000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0202","BCT-2025-0202","CDD","2025-12-02","2025-12-05","2026-12-05",30,"Chargé de veille et appels d'offres",395000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0203","BCT-2025-0203","CDD","2025-12-02","2025-12-10","2026-12-10",30,"Calqueur / dessinateur DAO",240000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0204","BCT-2025-0204","CDD","2025-12-12","2025-12-16","2026-12-16",30,"Ingénieur de contrôle",515000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0205","BCT-2025-0205","CDI","2025-12-15","2025-12-20","",120,"Responsable communication et marketing",610000,"Lomé — siège","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0206","BCT-2025-0206","CDD","2025-12-16","2025-12-24","2027-06-17",30,"Ingénieur de contrôle",555000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0207","BCT-2025-0207","CDD","2025-12-20","2025-12-25","2027-11-25",30,"Ingénieur chiffrage / économiste de la construction",575000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0208","BCT-2025-0208","Journalier / temporaire de chantier","2025-12-25","2025-12-29","2027-11-09",0,"Laborantin",225000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2025-0209","BCT-2025-0209","CDD","2025-12-24","2025-12-29","2027-03-24",30,"Chauffeur",150000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0210","BCT-2026-0210","Journalier / temporaire de chantier","2026-01-01","2026-01-07","2027-04-30",0,"Mécanicien",245000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0211","BCT-2026-0211","CDD","2026-01-13","2026-01-21","2027-04-16",30,"Assistant(e) comptable",260000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0212","BCT-2026-0212","Journalier / temporaire de chantier","2026-02-07","2026-02-14","2027-05-22",0,"Enquêteur social",130000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0213","BCT-2026-0213","CDD","2026-02-12","2026-02-18","2028-01-19",30,"Surveillant de travaux / assistant contrôleur",240000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0214","BCT-2026-0214","CDD","2026-02-23","2026-02-27","2026-09-03",30,"Laborantin",210000,"Chantier / terrain","Terminé",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0215","BCT-2026-0215","Journalier / temporaire de chantier","2026-02-25","2026-02-28","2027-12-20",0,"Coursier / planton",115000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0216","BCT-2026-0216","CDD","2026-02-27","2026-03-02","2027-10-23",30,"Assistant(e) de direction et secrétariat",285000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0217","BCT-2026-0217","CDD","2026-03-18","2026-03-27","2027-06-20",30,"Technicien informatique / support",290000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0218","BCT-2026-0218","Stage","2026-03-29","2026-04-06","2026-08-31",0,"Stagiaire (administration / gestion)",75000,"Lomé — siège","Terminé",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0219","BCT-2026-0219","CDD","2026-04-10","2026-04-19","2028-02-19",30,"Ingénieur assainissement",575000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0220","BCT-2026-0220","CDD","2026-04-14","2026-04-19","2027-07-13",30,"Ingénieur génie civil",570000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0221","BCT-2026-0221","CDD","2026-04-27","2026-04-30","2027-12-21",30,"Comptable",405000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0222","BCT-2026-0222","Journalier / temporaire de chantier","2026-04-26","2026-05-01","2027-05-25",0,"Surveillant de travaux / assistant contrôleur",260000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0223","BCT-2026-0223","CDD","2026-05-07","2026-05-13","2027-05-13",30,"Cartographe",355000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0224","BCT-2026-0224","CDD","2026-05-10","2026-05-20","2028-01-10",30,"Ingénieur bâtiment",560000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0225","BCT-2026-0225","CDD","2026-05-14","2026-05-21","2027-05-21",30,"Topographe",305000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0226","BCT-2026-0226","CDD","2026-05-24","2026-06-01","2028-05-01",30,"Modélisateur / dessinateur BIM",345000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0227","BCT-2026-0227","CDD","2026-05-28","2026-06-03","2027-06-03",30,"Ingénieur structures / béton armé",615000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0228","BCT-2026-0228","CDD","2026-05-30","2026-06-06","2028-05-14",30,"Technicien supérieur bâtiment / électricité",320000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0229","BCT-2026-0229","CDD","2026-05-31","2026-06-09","2028-05-09",30,"Chauffeur",140000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0230","BCT-2026-0230","Journalier / temporaire de chantier","2026-07-14","2026-07-22","2027-05-21",0,"Agent de maintenance",150000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0231","BCT-2026-0231","CDD","2026-08-10","2026-08-15","2028-03-30",30,"Chargé de mission auprès de la Direction",480000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0232","BCT-2026-0232","CDD","2026-08-07","2026-08-17","2028-01-20",30,"Technicien de laboratoire",295000,"Chantier / terrain","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0233","BCT-2026-0233","Journalier / temporaire de chantier","2026-08-16","2026-08-23","2027-06-20",0,"Inspecteur de chantier",290000,"Chantier / terrain","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0234","BCT-2026-0234","CDD","2026-08-27","2026-09-02","2027-11-26",30,"Assistant(e) RH",270000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0235","BCT-2026-0235","Journalier / temporaire de chantier","2026-08-29","2026-09-06","2027-11-16",0,"Gardien",115000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0236","BCT-2026-0236","Stage","2026-09-20","2026-09-30","2027-03-29",0,"Stagiaire (ingénierie)",85000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0237","BCT-2026-0237","Stage","2026-09-28","2026-10-01","2027-03-15",0,"Assistant(e) comptable",90000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0238","BCT-2026-0238","Stage","2026-10-08","2026-10-13","2027-03-27",0,"Archiviste / documentaliste",90000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0239","BCT-2026-0239","Stage","2026-10-21","2026-10-26","2027-04-24",0,"Aide-laborantin",85000,"Chantier / terrain","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0240","BCT-2026-0240","Stage","2026-10-25","2026-11-03","2027-05-02",0,"Stagiaire (ingénierie)",85000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0241","BCT-2026-0241","Stage","2026-10-30","2026-11-07","2027-04-21",0,"Stagiaire (ingénierie)",90000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0242","BCT-2026-0242","Stage","2026-10-31","2026-11-10","2027-05-09",0,"Géomaticien / analyste SIG",80000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0243","BCT-2026-0243","Stage","2026-11-16","2026-11-20","2027-05-04",0,"Chargé de recrutement et formation",85000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0244","BCT-2026-0244","Stage","2026-12-04","2026-12-07","2027-05-06",0,"Technicien de laboratoire",85000,"Chantier / terrain","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-BCT-2026-0245","BCT-2026-0245","Stage","2026-12-11","2026-12-14","2027-05-13",0,"Stagiaire (ingénierie)",85000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2024-0001","EXT-2024-0001","Consultance externe","2024-06-22","2024-06-28","2025-07-25",0,"Contrôleur de travaux",480000,"Chantier / terrain","Terminé",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2025-0002","EXT-2025-0002","Consultance externe","2025-03-04","2025-03-10","2026-06-06",0,"Sociologue",680000,"Lomé — siège","Terminé",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2025-0003","EXT-2025-0003","Consultance externe","2025-03-10","2025-03-19","2026-09-29",0,"Expert / consultant externe (spécialité à préciser)",910000,"Lomé — siège","Terminé",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2025-0004","EXT-2025-0004","Intérim / mise à disposition","2025-08-04","2025-08-12","2027-06-13",0,"Agent de sécurité",165000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-EXT-2025-0005","EXT-2025-0005","Intérim / mise à disposition","2025-08-10","2025-08-16","2027-11-25",0,"Agent d'entretien",150000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-EXT-2025-0006","EXT-2025-0006","Consultance externe","2025-10-03","2025-10-08","2027-06-08",0,"Spécialiste HSE / sécurité chantier",710000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2025-0007","EXT-2025-0007","Consultance externe","2025-10-07","2025-10-11","2027-11-29",0,"Contrôleur de travaux",530000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2025-0008","EXT-2025-0008","Consultance externe","2025-10-18","2025-10-21","2027-12-17",0,"Architecte",770000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2025-0009","EXT-2025-0009","Intérim / mise à disposition","2025-10-25","2025-11-01","2027-04-30",0,"Agent de sécurité",165000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-EXT-2025-0010","EXT-2025-0010","Consultance externe","2025-11-07","2025-11-10","2027-10-13",0,"Ingénieur ouvrages d'art",900000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2025-0011","EXT-2025-0011","Consultance externe","2025-12-10","2025-12-20","2027-11-18",0,"Contrôleur de travaux",485000,"Chantier / terrain","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2025-0012","EXT-2025-0012","Consultance externe","2025-12-15","2025-12-20","2027-01-20",0,"Contrôleur de travaux",500000,"Chantier / terrain","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0013","EXT-2026-0013","Consultance externe","2026-02-02","2026-02-08","2027-08-14",0,"Environnementaliste",690000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0014","EXT-2026-0014","Consultance externe","2026-02-04","2026-02-14","2027-07-09",0,"Ingénieur hydrologue / hydrogéologue",790000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0015","EXT-2026-0015","Consultance externe","2026-02-20","2026-02-27","2027-07-09",0,"Contrôleur de travaux",565000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0016","EXT-2026-0016","Consultance externe","2026-03-01","2026-03-10","2027-06-23",0,"Contrôleur de travaux",530000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0017","EXT-2026-0017","Consultance externe","2026-03-11","2026-03-18","2027-04-02",0,"Topographe",425000,"Chantier / terrain","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0018","EXT-2026-0018","Consultance externe","2026-03-22","2026-03-26","2027-04-23",0,"Expert / consultant externe (spécialité à préciser)",920000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0019","EXT-2026-0019","Consultance externe","2026-04-04","2026-04-08","2027-11-29",0,"Contrôleur technique de construction",700000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0020","EXT-2026-0020","Consultance externe","2026-04-14","2026-04-21","2027-07-21",0,"Sociologue",645000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0021","EXT-2026-0021","Consultance externe","2026-04-18","2026-04-24","2027-02-01",0,"Ingénieur transport / trafic",845000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0022","EXT-2026-0022","Consultance externe","2026-04-24","2026-04-29","2027-11-29",0,"Contrôleur de travaux",565000,"Chantier / terrain","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0023","EXT-2026-0023","Consultance externe","2026-04-26","2026-05-01","2027-03-21",0,"Expert / consultant externe (spécialité à préciser)",1010000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0024","EXT-2026-0024","Intérim / mise à disposition","2026-05-03","2026-05-12","2027-08-15",0,"Agent d'entretien",150000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0026","EXT-2026-0026","Consultance externe","2026-05-17","2026-05-24","2027-01-01",0,"Expert / consultant externe (spécialité à préciser)",855000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0027","EXT-2026-0027","Intérim / mise à disposition","2026-05-25","2026-05-28","2027-04-01",0,"Agent de sécurité",165000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0028","EXT-2026-0028","Intérim / mise à disposition","2026-05-25","2026-06-02","2027-06-03",0,"Agent d'entretien",150000,"Lomé — siège","En cours",30,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0029","EXT-2026-0029","Consultance externe","2026-05-26","2026-06-02","2026-12-19",0,"Expert en réinstallation (PAR)",855000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0030","EXT-2026-0030","Consultance externe","2026-07-01","2026-07-06","2027-09-30",0,"Ingénieur électricien",815000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0031","EXT-2026-0031","Consultance externe","2026-07-08","2026-07-17","2027-05-15",0,"Spécialiste genre et inclusion",665000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0032","EXT-2026-0032","Consultance externe","2026-07-30","2026-08-05","2027-09-04",0,"Contrôleur de travaux",575000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"],
      ["CTR-EXT-2026-0033","EXT-2026-0033","Consultance externe","2026-09-11","2026-09-18","2027-10-11",0,"Urbaniste / aménagiste",770000,"Lomé — siège","En cours",15,"","Contrat fictif — exemple"]
    ]
  },
  "CONGES": {
    "cols": ["DemandeID", "Matricule", "TypeConge", "DateDemande", "DateDebut", "DateFin", "Statut", "Validateur", "DateValidation", "Commentaire"],
    "rows": [
      ["CONG-2026-0001","BCT-2026-0231","Congé maladie","2026-11-15","2026-11-18","2026-12-02","Approuvé","Directeur des Ressources Humaines","2026-11-17","Demande fictive de démonstration"],
      ["CONG-2026-0002","BCT-2014-0059","Congé annuel","2026-02-27","2026-03-14","2026-03-16","En attente","À valider","","Demande fictive de démonstration"],
      ["CONG-2026-0003","BCT-2025-0209","Congé annuel","2026-10-21","2026-10-29","2026-11-01","Approuvé","Directeur des Ressources Humaines","2026-10-23","Demande fictive de démonstration"],
      ["CONG-2026-0004","BCT-2026-0211","Congé annuel","2026-04-06","2026-04-13","2026-04-14","Approuvé","Directeur des Ressources Humaines","2026-04-08","Demande fictive de démonstration"],
      ["CONG-2026-0005","BCT-2026-0232","Congé annuel","2026-11-13","2026-11-27","2026-11-30","Approuvé","Directeur des Ressources Humaines","2026-11-15","Demande fictive de démonstration"],
      ["CONG-2026-0006","BCT-2011-0026","Congé annuel","2026-08-19","2026-09-05","2026-09-15","En attente","À valider","","Demande fictive de démonstration"],
      ["CONG-2026-0007","BCT-2022-0134","Permission","2026-07-27","2026-08-11","2026-08-25","Approuvé","Directeur des Ressources Humaines","2026-07-29","Demande fictive de démonstration"],
      ["CONG-2026-0008","BCT-2012-0041","Congé annuel","2026-09-19","2026-09-22","2026-09-29","Approuvé","Directeur des Ressources Humaines","2026-09-21","Demande fictive de démonstration"],
      ["CONG-2026-0009","BCT-2008-0006","Permission","2026-03-24","2026-04-08","2026-04-11","Approuvé","Directeur des Ressources Humaines","2026-03-26","Demande fictive de démonstration"],
      ["CONG-2026-0010","BCT-2024-0151","Congé maladie","2026-07-16","2026-08-05","2026-08-08","En attente","À valider","","Demande fictive de démonstration"],
      ["CONG-2026-0011","BCT-2016-0076","Congé annuel","2026-06-18","2026-07-02","2026-07-07","Approuvé","Directeur des Ressources Humaines","2026-06-20","Demande fictive de démonstration"],
      ["CONG-2026-0012","BCT-2011-0033","Congé maladie","2026-10-19","2026-10-25","2026-10-27","Approuvé","Directeur des Ressources Humaines","2026-10-21","Demande fictive de démonstration"],
      ["CONG-2026-0013","BCT-2011-0036","Congé annuel","2026-08-31","2026-09-15","2026-09-29","Approuvé","Directeur des Ressources Humaines","2026-09-02","Demande fictive de démonstration"],
      ["CONG-2026-0014","BCT-2024-0158","Congé maladie","2026-01-18","2026-01-30","2026-02-01","Approuvé","Directeur des Ressources Humaines","2026-01-20","Demande fictive de démonstration"],
      ["CONG-2026-0015","BCT-2023-0141","Permission","2026-02-26","2026-03-06","2026-03-20","En attente","À valider","","Demande fictive de démonstration"],
      ["CONG-2026-0016","BCT-2025-0175","Congé annuel","2026-04-21","2026-04-28","2026-04-30","En attente","À valider","","Demande fictive de démonstration"],
      ["CONG-2026-0017","BCT-2008-0008","Congé annuel","2026-03-22","2026-04-10","2026-04-17","Approuvé","Directeur des Ressources Humaines","2026-03-24","Demande fictive de démonstration"],
      ["CONG-2026-0018","BCT-2011-0030","Congé maladie","2026-09-11","2026-09-25","2026-09-28","Approuvé","Directeur des Ressources Humaines","2026-09-13","Demande fictive de démonstration"],
      ["CONG-2026-0019","BCT-2025-0202","Permission","2026-04-22","2026-05-05","2026-05-19","Approuvé","Directeur des Ressources Humaines","2026-04-24","Demande fictive de démonstration"],
      ["CONG-2026-0020","BCT-2011-0025","Congé maladie","2026-08-30","2026-09-14","2026-09-15","En attente","À valider","","Demande fictive de démonstration"],
      ["CONG-2026-0021","BCT-2014-0061","Permission","2026-10-01","2026-10-13","2026-10-23","Approuvé","Directeur des Ressources Humaines","2026-10-03","Demande fictive de démonstration"],
      ["CONG-2026-0022","BCT-2025-0172","Congé annuel","2026-02-17","2026-02-23","2026-02-25","Approuvé","Directeur des Ressources Humaines","2026-02-19","Demande fictive de démonstration"],
      ["CONG-2026-0023","BCT-2025-0197","Congé maladie","2026-03-25","2026-04-04","2026-04-09","Approuvé","Directeur des Ressources Humaines","2026-03-27","Demande fictive de démonstration"],
      ["CONG-2026-0024","BCT-2008-0003","Absence autorisée","2026-02-19","2026-03-09","2026-03-11","Approuvé","Directeur des Ressources Humaines","2026-02-21","Demande fictive de démonstration"],
      ["CONG-2026-0025","BCT-2026-0233","Congé annuel","2026-04-19","2026-04-22","2026-05-02","Approuvé","Directeur des Ressources Humaines","2026-04-21","Demande fictive de démonstration"],
      ["CONG-2026-0026","BCT-2025-0176","Congé annuel","2026-08-05","2026-08-12","2026-08-14","En attente","À valider","","Demande fictive de démonstration"],
      ["CONG-2026-0027","BCT-2014-0055","Congé maladie","2026-09-19","2026-10-09","2026-10-14","Approuvé","Directeur des Ressources Humaines","2026-09-21","Demande fictive de démonstration"],
      ["CONG-2026-0028","BCT-2025-0178","Permission","2026-01-29","2026-02-13","2026-02-20","Approuvé","Directeur des Ressources Humaines","2026-01-31","Demande fictive de démonstration"],
      ["CONG-2026-0029","BCT-2021-0120","Congé annuel","2026-01-24","2026-02-10","2026-02-24","En attente","À valider","","Demande fictive de démonstration"],
      ["CONG-2026-0030","BCT-2012-0040","Congé maladie","2026-03-21","2026-03-30","2026-04-09","Approuvé","Directeur des Ressources Humaines","2026-03-23","Demande fictive de démonstration"],
      ["CONG-2026-0031","BCT-2025-0207","Absence autorisée","2026-11-19","2026-11-29","2026-12-02","Approuvé","Directeur des Ressources Humaines","2026-11-21","Demande fictive de démonstration"],
      ["CONG-2026-0032","BCT-2012-0045","Congé annuel","2026-09-12","2026-09-20","2026-09-30","Approuvé","Directeur des Ressources Humaines","2026-09-14","Demande fictive de démonstration"],
      ["CONG-2026-0033","BCT-2009-0012","Absence autorisée","2026-08-01","2026-08-12","2026-08-14","Approuvé","Directeur des Ressources Humaines","2026-08-03","Demande fictive de démonstration"],
      ["CONG-2026-0034","BCT-2008-0002","Permission","2026-02-25","2026-02-28","2026-03-05","Refusé","Directeur des Ressources Humaines","2026-02-27","Demande fictive de démonstration"],
      ["CONG-2026-0035","BCT-2016-0075","Congé annuel","2026-04-04","2026-04-20","2026-04-27","Approuvé","Directeur des Ressources Humaines","2026-04-06","Demande fictive de démonstration"],
      ["CONG-2026-0036","BCT-2015-0066","Permission","2026-02-10","2026-03-02","2026-03-09","Refusé","Directeur des Ressources Humaines","2026-02-12","Demande fictive de démonstration"],
      ["CONG-2026-0037","BCT-2025-0193","Permission","2026-02-27","2026-03-11","2026-03-21","En attente","À valider","","Demande fictive de démonstration"],
      ["CONG-2026-0038","BCT-2012-0044","Congé annuel","2026-06-22","2026-07-05","2026-07-15","Approuvé","Directeur des Ressources Humaines","2026-06-24","Demande fictive de démonstration"],
      ["CONG-2026-0039","BCT-2010-0023","Congé annuel","2026-10-01","2026-10-09","2026-10-19","Approuvé","Directeur des Ressources Humaines","2026-10-03","Demande fictive de démonstration"],
      ["CONG-2026-0040","BCT-2013-0053","Permission","2026-02-25","2026-03-04","2026-03-09","En attente","À valider","","Demande fictive de démonstration"],
      ["CONG-2026-0041","BCT-2026-0219","Congé maladie","2026-11-17","2026-12-02","2026-12-16","Approuvé","Directeur des Ressources Humaines","2026-11-19","Demande fictive de démonstration"],
      ["CONG-2026-0042","BCT-2012-0039","Congé annuel","2026-01-17","2026-02-01","2026-02-02","Approuvé","Directeur des Ressources Humaines","2026-01-19","Demande fictive de démonstration"],
      ["CONG-2026-0043","BCT-2026-0221","Congé annuel","2026-11-17","2026-11-22","2026-11-25","En attente","À valider","","Demande fictive de démonstration"],
      ["CONG-2026-0044","BCT-2008-0001","Congé annuel","2026-01-12","2026-01-23","2026-01-26","En attente","À valider","","Demande fictive de démonstration"],
      ["CONG-2026-0045","BCT-2025-0182","Congé maladie","2026-01-18","2026-01-27","2026-01-29","Approuvé","Directeur des Ressources Humaines","2026-01-20","Demande fictive de démonstration"],
      ["CONG-2026-0046","BCT-2016-0080","Absence autorisée","2026-08-01","2026-08-10","2026-08-17","Approuvé","Directeur des Ressources Humaines","2026-08-03","Demande fictive de démonstration"],
      ["CONG-2026-0047","BCT-2015-0068","Absence autorisée","2026-05-06","2026-05-19","2026-05-24","Approuvé","Directeur des Ressources Humaines","2026-05-08","Demande fictive de démonstration"],
      ["CONG-2026-0048","BCT-2020-0114","Congé annuel","2026-01-16","2026-01-19","2026-01-22","Approuvé","Directeur des Ressources Humaines","2026-01-18","Demande fictive de démonstration"],
      ["CONG-2026-0049","BCT-2012-0042","Congé annuel","2026-09-01","2026-09-12","2026-09-14","Approuvé","Directeur des Ressources Humaines","2026-09-03","Demande fictive de démonstration"],
      ["CONG-2026-0050","BCT-2019-0107","Permission","2026-02-17","2026-02-24","2026-03-10","Approuvé","Directeur des Ressources Humaines","2026-02-19","Demande fictive de démonstration"],
      ["CONG-2026-0051","BCT-2023-0136","Congé annuel","2026-01-12","2026-01-19","2026-01-21","Refusé","Directeur des Ressources Humaines","2026-01-14","Demande fictive de démonstration"],
      ["CONG-2026-0052","BCT-2017-0082","Congé maladie","2026-05-23","2026-06-05","2026-06-19","Approuvé","Directeur des Ressources Humaines","2026-05-25","Demande fictive de démonstration"],
      ["CONG-2026-0053","BCT-2026-0216","Permission","2026-02-06","2026-02-20","2026-03-02","Refusé","Directeur des Ressources Humaines","2026-02-08","Demande fictive de démonstration"],
      ["CONG-2026-0054","BCT-2016-0078","Congé annuel","2026-10-31","2026-11-09","2026-11-23","En attente","À valider","","Demande fictive de démonstration"],
      ["CONG-2026-0055","BCT-2009-0011","Permission","2026-11-18","2026-12-05","2026-12-07","Approuvé","Directeur des Ressources Humaines","2026-11-20","Demande fictive de démonstration"],
      ["CONG-2026-0056","BCT-2026-0223","Congé maladie","2026-10-28","2026-11-03","2026-11-13","Approuvé","Directeur des Ressources Humaines","2026-10-30","Demande fictive de démonstration"],
      ["CONG-2026-0057","BCT-2025-0198","Congé annuel","2026-10-03","2026-10-13","2026-10-18","Approuvé","Directeur des Ressources Humaines","2026-10-05","Demande fictive de démonstration"],
      ["CONG-2026-0058","BCT-2014-0063","Absence autorisée","2026-10-03","2026-10-18","2026-10-28","Approuvé","Directeur des Ressources Humaines","2026-10-05","Demande fictive de démonstration"]
    ]
  },
  "PROJETS": {
    "cols": ["ProjetID", "Libelle", "Budget"],
    "rows": [
      ["PRJ001","Construction d'un bâtiment administratif",185000000],
      ["PRJ002","Réhabilitation d'une école primaire",92500000],
      ["PRJ003","Contrôle d'un ouvrage hydraulique",143000000],
      ["PRJ004","Études et suivi d'une voirie urbaine",212000000],
      ["PRJ005","Aménagement d'un centre de santé",118000000],
      ["PRJ006","Étude géotechnique et topographique",67500000],
      ["PRJ007","Réhabilitation d'une route nationale — contrôle des travaux",480000000],
      ["PRJ008","Construction d'un pont — études d'exécution",260000000],
      ["PRJ009","Alimentation en eau potable de 12 localités — études et contrôle",320000000],
      ["PRJ010","Étude d'impact environnemental et social — corridor routier",95000000],
      ["PRJ011","Lotissement et viabilisation d'un site urbain — VRD",175000000],
      ["PRJ012","Centrale solaire photovoltaïque — études et contrôle",210000000],
      ["PRJ000","Frais généraux et structure (hors projet)",0]
    ]
  },
  "CENTRES_COUTS": {
    "cols": ["CentreCoutID", "Libelle", "Responsable", "ProjetID", "Actif"],
    "rows": [
      ["CC-DEMO-001","Centre de coûts — Construction d'un bâtiment administratif","Responsable DEMO","PRJ001","Oui"],
      ["CC-DEMO-002","Centre de coûts — Réhabilitation d'une école primaire","Responsable DEMO","PRJ002","Oui"],
      ["CC-DEMO-003","Centre de coûts — Contrôle d'un ouvrage hydraulique","Responsable DEMO","PRJ003","Oui"],
      ["CC-DEMO-004","Centre de coûts — Études et suivi d'une voirie urbaine","Responsable DEMO","PRJ004","Oui"],
      ["CC-DEMO-005","Centre de coûts — Aménagement d'un centre de santé","Responsable DEMO","PRJ005","Oui"],
      ["CC-DEMO-006","Centre de coûts — Étude géotechnique et topographique","Responsable DEMO","PRJ006","Oui"],
      ["CC-DEMO-007","Centre de coûts — Réhabilitation d'une route nationale — contrôle des travaux","Responsable DEMO","PRJ007","Oui"],
      ["CC-DEMO-008","Centre de coûts — Construction d'un pont — études d'exécution","Responsable DEMO","PRJ008","Oui"],
      ["CC-DEMO-009","Centre de coûts — Alimentation en eau potable de 12 localités — études et contrôle","Responsable DEMO","PRJ009","Oui"],
      ["CC-DEMO-010","Centre de coûts — Étude d'impact environnemental et social — corridor routier","Responsable DEMO","PRJ010","Oui"],
      ["CC-DEMO-011","Centre de coûts — Lotissement et viabilisation d'un site urbain — VRD","Responsable DEMO","PRJ011","Oui"],
      ["CC-DEMO-012","Centre de coûts — Centrale solaire photovoltaïque — études et contrôle","Responsable DEMO","PRJ012","Oui"],
      ["CC-DEMO-013","Centre de coûts — Frais généraux et structure (hors projet)","Responsable DEMO","PRJ000","Oui"]
    ]
  },
  "PRESENCES": {
    "cols": ["Matricule", "Mois", "Presence", "Annee", "JoursAbsence", "JoursConge", "Commentaire", "Validation"],
    "rows": [
      ["BCT-2010-0023",11,30,2026,0,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2017-0086",11,26,2026,4,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2017-0081",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2014-0060",11,28,2026,2,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2012-0038",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0187",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2023-0143",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2008-0008",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2016-0075",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2009-0014",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2011-0034",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2011-0031",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2011-0035",11,28,2026,2,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2008-0003",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2023-0139",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2020-0113",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2014-0056",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2013-0053",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2014-0055",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2011-0032",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2012-0045",11,30,2026,0,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2020-0115",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2013-0046",11,29,2026,1,0,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2020-0118",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2017-0083",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2015-0065",11,26,2026,4,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2013-0047",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2021-0122",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2017-0082",11,28,2026,2,3,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0025",11,13,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2008-0001",11,27,2026,3,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2008-0002",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2008-0004",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2008-0005",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2008-0006",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2008-0007",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2009-0009",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2009-0010",11,28,2026,2,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2009-0011",11,28,2026,2,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2009-0012",11,26,2026,4,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2009-0013",11,30,2026,0,0,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2009-0015",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2009-0016",11,28,2026,2,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2009-0017",11,30,2026,0,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2009-0018",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2009-0019",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2010-0020",11,29,2026,1,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2010-0021",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2010-0022",11,26,2026,4,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2010-0024",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2011-0025",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2011-0026",11,30,2026,0,0,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2011-0027",11,30,2026,0,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2011-0028",11,30,2026,0,5,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2011-0029",11,26,2026,4,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2011-0030",11,28,2026,2,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2011-0033",11,28,2026,2,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2011-0036",11,30,2026,0,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2012-0037",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2012-0039",11,30,2026,0,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2012-0040",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2012-0041",11,28,2026,2,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2012-0042",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2012-0043",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2012-0044",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2013-0048",11,26,2026,4,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2013-0049",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2013-0050",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2013-0051",11,26,2026,4,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2013-0052",11,28,2026,2,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2013-0054",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2014-0057",11,29,2026,1,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2014-0058",11,28,2026,2,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2014-0059",11,26,2026,4,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2014-0061",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2014-0062",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2014-0063",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2015-0064",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2015-0066",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2015-0067",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2015-0068",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2015-0069",11,27,2026,3,5,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2015-0070",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2015-0071",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2015-0072",11,26,2026,4,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2016-0073",11,30,2026,0,3,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2016-0074",11,30,2026,0,0,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2016-0076",11,0,2026,30,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2016-0077",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2016-0078",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2016-0079",11,30,2026,0,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2016-0080",11,26,2026,4,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2017-0084",11,28,2026,2,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2017-0085",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2017-0087",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2017-0088",11,27,2026,3,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2018-0089",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2018-0090",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2018-0091",11,26,2026,4,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2018-0092",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2018-0093",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2018-0094",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2018-0095",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2019-0096",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2019-0097",11,30,2026,0,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2019-0098",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2019-0100",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2019-0101",11,26,2026,4,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2019-0102",11,28,2026,2,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2019-0103",11,28,2026,2,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2019-0104",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2019-0106",11,0,2026,30,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2019-0107",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2019-0108",11,30,2026,0,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2020-0110",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2020-0111",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2020-0114",11,28,2026,2,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2020-0116",11,30,2026,0,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2020-0117",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2021-0120",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2021-0123",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2021-0126",11,0,2026,30,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2021-0127",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2022-0130",11,28,2026,2,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2022-0131",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2022-0134",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2023-0135",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2023-0136",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2023-0140",11,30,2026,0,3,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2023-0141",11,26,2026,4,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2023-0145",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2024-0146",11,30,2026,0,0,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2024-0147",11,29,2026,1,0,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2024-0148",11,26,2026,4,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2024-0150",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2024-0151",11,30,2026,0,0,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2024-0153",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2024-0158",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2024-0164",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0165",11,27,2026,3,0,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2025-0171",11,29,2026,1,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0172",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0173",11,17,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0174",11,28,2026,2,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0175",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0176",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0177",11,29,2026,1,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0178",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0180",11,14,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0181",11,17,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0182",11,30,2026,0,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0183",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0184",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0186",11,30,2026,0,0,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2025-0188",11,28,2026,2,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0189",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0190",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0191",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0192",11,21,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0193",11,29,2026,1,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0194",11,29,2026,1,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0195",11,22,2026,0,0,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2025-0196",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0197",11,15,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0198",11,29,2026,1,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0199",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0200",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0201",11,26,2026,4,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0202",11,30,2026,0,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0203",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0204",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0206",11,30,2026,0,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0207",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0208",11,16,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2025-0209",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0210",11,16,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0211",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0212",11,19,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0213",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0215",11,12,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0216",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0217",11,26,2026,4,0,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2026-0219",11,26,2026,4,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0220",11,27,2026,3,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0221",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0222",11,21,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0223",11,30,2026,0,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0224",11,30,2026,0,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0225",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0226",11,30,2026,0,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0227",11,29,2026,1,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0228",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0229",11,29,2026,1,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0230",11,26,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0231",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0232",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0233",11,19,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0234",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0235",11,14,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0236",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0237",11,30,2026,0,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0238",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0239",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0240",11,26,2026,4,0,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2026-0241",11,30,2026,0,3,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0242",11,30,2026,0,5,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0243",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["BCT-2026-0244",11,30,2026,0,0,"Présence fictive — novembre 2026","En attente"],
      ["BCT-2026-0245",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2025-0004",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2025-0005",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2025-0006",11,16,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2025-0007",11,10,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2025-0008",11,16,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2025-0009",11,30,2026,0,0,"Présence fictive — novembre 2026","En attente"],
      ["EXT-2025-0010",11,10,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2025-0011",11,15,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2025-0012",11,9,2026,0,0,"Présence fictive — novembre 2026","En attente"],
      ["EXT-2026-0013",11,18,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0014",11,4,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0015",11,13,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0016",11,15,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0017",11,11,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0018",11,11,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0019",11,18,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0020",11,16,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0021",11,17,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0022",11,12,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0023",11,18,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0024",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0026",11,9,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0027",11,29,2026,1,3,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0028",11,30,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0029",11,16,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0030",11,8,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0031",11,5,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0032",11,5,2026,0,0,"Présence fictive — novembre 2026","Validé"],
      ["EXT-2026-0033",11,12,2026,0,0,"Présence fictive — novembre 2026","Validé"]
    ]
  },
  "MISSIONS": {
    "cols": ["Matricule", "ProjetID", "MontantMission", "Mois", "Annee", "LibelleMission", "DateDebut", "DateFin", "Validation"],
    "rows": [
      ["BCT-2011-0026","PRJ002",40000,11,2026,"Mission terrain PRJ002","2026-11-16","2026-11-20","Validé"],
      ["BCT-2011-0029","PRJ007",55000,11,2026,"Mission terrain PRJ007","2026-11-22","2026-11-24","Validé"],
      ["BCT-2022-0131","PRJ007",40000,11,2026,"Mission terrain PRJ007","2026-11-16","2026-11-21","Validé"],
      ["BCT-2018-0095","PRJ010",27500,11,2026,"Mission terrain PRJ010","2026-11-20","2026-11-23","Validé"],
      ["BCT-2014-0063","PRJ012",27500,11,2026,"Mission terrain PRJ012","2026-11-11","2026-11-16","Validé"],
      ["BCT-2023-0140","PRJ012",40000,11,2026,"Mission terrain PRJ012","2026-11-08","2026-11-11","Validé"],
      ["BCT-2014-0059","PRJ007",180000,11,2026,"Mission terrain PRJ007","2026-11-18","2026-11-19","Validé"],
      ["BCT-2023-0139","PRJ011",40000,11,2026,"Mission terrain PRJ011","2026-11-20","2026-11-23","Validé"],
      ["BCT-2025-0174","PRJ004",120000,11,2026,"Mission terrain PRJ004","2026-11-12","2026-11-14","Validé"],
      ["BCT-2017-0088","PRJ010",55000,11,2026,"Mission terrain PRJ010","2026-11-20","2026-11-23","Validé"],
      ["BCT-2026-0232","PRJ003",80000,11,2026,"Mission terrain PRJ003","2026-11-18","2026-11-21","Validé"],
      ["BCT-2025-0198","PRJ009",27500,11,2026,"Mission terrain PRJ009","2026-11-03","2026-11-08","Validé"],
      ["BCT-2014-0061","PRJ004",40000,11,2026,"Mission terrain PRJ004","2026-11-02","2026-11-05","Validé"],
      ["BCT-2011-0036","PRJ006",40000,11,2026,"Mission terrain PRJ006","2026-11-17","2026-11-18","Validé"],
      ["BCT-2025-0165","PRJ007",180000,11,2026,"Mission terrain PRJ007","2026-11-11","2026-11-15","Validé"],
      ["BCT-2025-0206","PRJ007",40000,11,2026,"Mission terrain PRJ007","2026-11-22","2026-11-23","Validé"],
      ["BCT-2008-0003","PRJ008",27500,11,2026,"Mission terrain PRJ008","2026-11-16","2026-11-19","Validé"],
      ["BCT-2026-0223","PRJ011",55000,11,2026,"Mission terrain PRJ011","2026-11-13","2026-11-14","Validé"],
      ["BCT-2025-0201","PRJ012",40000,11,2026,"Mission terrain PRJ012","2026-11-06","2026-11-08","Validé"],
      ["BCT-2011-0034","PRJ009",40000,11,2026,"Mission terrain PRJ009","2026-11-12","2026-11-17","En attente"],
      ["BCT-2020-0114","PRJ012",40000,11,2026,"Mission terrain PRJ012","2026-11-13","2026-11-16","En attente"],
      ["BCT-2009-0016","PRJ003",27500,11,2026,"Mission terrain PRJ003","2026-11-08","2026-11-11","En attente"],
      ["BCT-2017-0087","PRJ010",120000,11,2026,"Mission terrain PRJ010","2026-11-11","2026-11-13","Validé"],
      ["BCT-2024-0158","PRJ008",120000,11,2026,"Mission terrain PRJ008","2026-11-24","2026-11-26","Validé"],
      ["BCT-2012-0039","PRJ007",120000,11,2026,"Mission terrain PRJ007","2026-11-22","2026-11-27","Validé"],
      ["BCT-2008-0002","PRJ008",120000,11,2026,"Mission terrain PRJ008","2026-11-21","2026-11-26","Validé"],
      ["BCT-2011-0033","PRJ007",80000,11,2026,"Mission terrain PRJ007","2026-11-19","2026-11-23","Validé"],
      ["BCT-2009-0019","PRJ009",40000,11,2026,"Mission terrain PRJ009","2026-11-22","2026-11-27","Validé"],
      ["BCT-2016-0073","PRJ006",180000,11,2026,"Mission terrain PRJ006","2026-11-13","2026-11-15","Validé"],
      ["BCT-2016-0075","PRJ003",120000,11,2026,"Mission terrain PRJ003","2026-11-02","2026-11-06","Validé"],
      ["BCT-2017-0084","PRJ001",40000,11,2026,"Mission terrain PRJ001","2026-11-22","2026-11-27","Validé"],
      ["BCT-2019-0107","PRJ011",80000,11,2026,"Mission terrain PRJ011","2026-11-21","2026-11-24","Validé"],
      ["BCT-2011-0035","PRJ002",27500,11,2026,"Mission terrain PRJ002","2026-11-06","2026-11-08","Validé"],
      ["BCT-2011-0031","PRJ003",55000,11,2026,"Mission terrain PRJ003","2026-11-18","2026-11-19","Validé"],
      ["BCT-2026-0220","PRJ009",80000,11,2026,"Mission terrain PRJ009","2026-11-22","2026-11-23","Validé"],
      ["BCT-2014-0057","PRJ002",120000,11,2026,"Mission terrain PRJ002","2026-11-23","2026-11-28","Validé"],
      ["BCT-2009-0012","PRJ009",80000,11,2026,"Mission terrain PRJ009","2026-11-18","2026-11-19","Validé"],
      ["BCT-2026-0219","PRJ004",40000,11,2026,"Mission terrain PRJ004","2026-11-22","2026-11-23","En attente"],
      ["BCT-2025-0184","PRJ011",55000,11,2026,"Mission terrain PRJ011","2026-11-21","2026-11-26","Validé"],
      ["BCT-2008-0008","PRJ002",27500,11,2026,"Mission terrain PRJ002","2026-11-14","2026-11-17","Validé"],
      ["BCT-2024-0151","PRJ007",27500,11,2026,"Mission terrain PRJ007","2026-11-02","2026-11-03","Validé"],
      ["BCT-2021-0123","PRJ007",27500,11,2026,"Mission terrain PRJ007","2026-11-05","2026-11-08","Validé"],
      ["BCT-2020-0111","PRJ007",40000,11,2026,"Mission terrain PRJ007","2026-11-03","2026-11-05","Validé"],
      ["BCT-2026-0225","PRJ007",40000,11,2026,"Mission terrain PRJ007","2026-11-20","2026-11-23","Validé"],
      ["BCT-2024-0147","PRJ007",27500,11,2026,"Mission terrain PRJ007","2026-11-21","2026-11-26","Validé"],
      ["BCT-2022-0130","PRJ011",40000,11,2026,"Mission terrain PRJ011","2026-11-01","2026-11-04","Validé"],
      ["BCT-2020-0110","PRJ007",27500,11,2026,"Mission terrain PRJ007","2026-11-12","2026-11-14","Validé"],
      ["BCT-2012-0040","PRJ005",27500,11,2026,"Mission terrain PRJ005","2026-11-18","2026-11-20","Validé"]
    ]
  },
  "HEURES_SUP": {
    "cols": ["ID", "Matricule", "Date", "Mois", "Annee", "Heures", "Coefficient", "ProjetID", "Validation"],
    "rows": [
      ["HS-2026-0001","BCT-2026-0234","2026-11-20",11,2026,2,1.15,"PRJ007","Validé"],
      ["HS-2026-0002","BCT-2019-0108","2026-11-08",11,2026,3,1.15,"PRJ003","Validé"],
      ["HS-2026-0003","BCT-2024-0158","2026-11-16",11,2026,3,1.15,"PRJ008","Validé"],
      ["HS-2026-0004","BCT-2013-0047","2026-11-25",11,2026,5,1.15,"PRJ004","Validé"],
      ["HS-2026-0005","BCT-2025-0201","2026-11-24",11,2026,8,1.15,"PRJ012","En attente"],
      ["HS-2026-0006","BCT-2011-0026","2026-11-09",11,2026,3,1.15,"PRJ002","Validé"],
      ["HS-2026-0007","BCT-2025-0197","2026-11-02",11,2026,8,1.15,"PRJ007","Validé"],
      ["HS-2026-0008","BCT-2025-0200","2026-11-21",11,2026,3,1.15,"PRJ007","Validé"],
      ["HS-2026-0009","BCT-2026-0229","2026-11-25",11,2026,3,1.15,"PRJ004","Validé"],
      ["HS-2026-0010","BCT-2026-0226","2026-11-22",11,2026,2,1.15,"PRJ001","Validé"],
      ["HS-2026-0011","BCT-2026-0223","2026-11-22",11,2026,8,1.15,"PRJ011","Validé"],
      ["HS-2026-0012","BCT-2026-0215","2026-11-16",11,2026,12,1.15,"PRJ004","Validé"],
      ["HS-2026-0013","BCT-2015-0065","2026-11-25",11,2026,2,1.15,"PRJ004","Validé"],
      ["HS-2026-0014","BCT-2025-0191","2026-11-06",11,2026,10,1.15,"PRJ004","En attente"],
      ["HS-2026-0015","BCT-2009-0017","2026-11-23",11,2026,2,1.15,"PRJ003","Validé"],
      ["HS-2026-0016","BCT-2014-0058","2026-11-05",11,2026,5,1.15,"PRJ004","Validé"],
      ["HS-2026-0017","BCT-2026-0216","2026-11-09",11,2026,8,1.15,"PRJ004","En attente"],
      ["HS-2026-0018","BCT-2025-0195","2026-11-24",11,2026,8,1.15,"PRJ008","Validé"],
      ["HS-2026-0019","BCT-2009-0018","2026-11-19",11,2026,10,1.15,"PRJ003","Validé"],
      ["HS-2026-0020","BCT-2011-0031","2026-11-02",11,2026,8,1.15,"PRJ003","Validé"],
      ["HS-2026-0021","BCT-2019-0101","2026-11-14",11,2026,12,1.15,"PRJ004","Validé"],
      ["HS-2026-0022","BCT-2025-0189","2026-11-20",11,2026,4,1.15,"PRJ004","Validé"],
      ["HS-2026-0023","BCT-2013-0048","2026-11-26",11,2026,5,1.15,"PRJ004","Validé"],
      ["HS-2026-0024","BCT-2009-0019","2026-11-07",11,2026,12,1.15,"PRJ009","Validé"],
      ["HS-2026-0025","BCT-2026-0225","2026-11-21",11,2026,5,1.15,"PRJ007","Validé"],
      ["HS-2026-0026","BCT-2025-0192","2026-11-05",11,2026,4,1.15,"PRJ009","Validé"],
      ["HS-2026-0027","BCT-2011-0025","2026-11-20",11,2026,6,1.15,"PRJ007","Validé"],
      ["HS-2026-0028","BCT-2018-0095","2026-11-02",11,2026,8,1.15,"PRJ010","Validé"],
      ["HS-2026-0029","BCT-2026-0210","2026-11-08",11,2026,5,1.15,"PRJ004","Validé"],
      ["HS-2026-0030","BCT-2008-0006","2026-11-05",11,2026,8,1.15,"PRJ004","Validé"],
      ["HS-2026-0031","BCT-2013-0049","2026-11-21",11,2026,4,1.15,"PRJ004","Validé"],
      ["HS-2026-0032","BCT-2024-0148","2026-11-08",11,2026,2,1.15,"PRJ004","Validé"],
      ["HS-2026-0033","BCT-2025-0193","2026-11-09",11,2026,3,1.15,"PRJ007","Validé"],
      ["HS-2026-0034","BCT-2023-0135","2026-11-09",11,2026,4,1.15,"PRJ008","Validé"],
      ["HS-2026-0035","BCT-2025-0203","2026-11-26",11,2026,4,1.15,"PRJ007","Validé"],
      ["HS-2026-0036","BCT-2010-0021","2026-11-04",11,2026,10,1.15,"PRJ004","Validé"],
      ["HS-2026-0037","BCT-2026-0228","2026-11-14",11,2026,4,1.15,"PRJ007","Validé"],
      ["HS-2026-0038","BCT-2012-0044","2026-11-25",11,2026,12,1.15,"PRJ004","Validé"],
      ["HS-2026-0039","BCT-2025-0172","2026-11-04",11,2026,8,1.15,"PRJ004","Validé"],
      ["HS-2026-0040","BCT-2011-0033","2026-11-08",11,2026,4,1.15,"PRJ007","Validé"]
    ]
  }
};

/* ==========================================================================
   SECTION 1 — CONSTANTES
   ========================================================================== */
const LS_KEY = 'BCT_ERP_DB_V9';
const SS_KEY = 'BCT_ERP_SESSION_V9';
const MONTHS = ['Janvier', 'Février', 'Mars', 'Avril', 'Mai', 'Juin', 'Juillet', 'Août', 'Septembre', 'Octobre', 'Novembre', 'Décembre'];
const RUB_COLORS = { '01': '#5B6B7F', '02': '#0F6B78', '03': '#2E7D5B', '04': '#B45F06', '05': '#6B4C9A', '06': '#17365D' };
const KPI_COLORS = ['#0F6B78', '#B45F06', '#2E7D5B', '#17365D', '#D97706', '#6B4C9A'];
const KPI_TARGETS = ['EMPLOYES', 'CALCUL_PAIE', 'ETAT_BANCAIRE', 'DASHBOARD_FINANCE', 'CONTRATS', 'CONGES'];
const KPI_FORMATS = ['int', 'money', 'money', 'money', 'int', 'int'];
const STATUS_TARGETS = ['VALIDATIONS_PAIE', 'ECRITURES_COMPTABLES', 'ALERTES'];
const LEVELS = ['Admin', 'Saisie', 'Lecture', 'Aucun'];

/* Les 6 rubriques et leurs feuilles, dans l'ordre exact des onglets du classeur */
const RUB_SHEETS = {
  '01': ['PARAMETRES', 'RUBRIQUES_PAIE', 'BAREMES', 'ASSIETTES', 'PARAMETRES_CONVENTION', 'BAREME_IRPP', 'REGIMES_PERSONNEL', 'LISTES_REFERENCE'],
  '02': ['EMPLOYES', 'REFERENTIEL_PERSONNEL', 'SERVICES', 'FONCTIONS', 'HIERARCHIE', 'CONTRATS', 'CONGES'],
  '03': ['PROJETS', 'CENTRES_COUTS', 'PRESENCES', 'MISSIONS', 'HEURES_SUP'],
  '04': ['PERIODE_PAIE', 'PRIMES', 'AVANCES', 'PRETS', 'MOUVEMENTS_PAIE', 'PAIE_ENTETE', 'CALCUL_PAIE', 'BULLETIN', 'SIMULATION_12M', 'HISTORIQUE_PAIE', 'VALIDATIONS_PAIE'],
  '05': ['ETAT_BANCAIRE', 'ETAT_CNSS', 'ETAT_FISCAL', 'ECRITURES_COMPTABLES', 'VENTILATION_ANALYTIQUE'],
  '06': ['ADMINISTRATION_GENERALE', 'DASHBOARD_RH', 'DASHBOARD_FINANCE', 'DASHBOARD_PROJET', 'ALERTES', 'AUDIT_LOG', 'UTILISATEURS', 'ADMIN_ACCES', 'GUIDE_UTILISATION']
};
const RUB_CODES = Object.keys(RUB_SHEETS);
const SHEET_ORDER = ['ACCUEIL'].concat(...RUB_CODES.map(c => RUB_SHEETS[c]));
const RUB_OF = {};
RUB_CODES.forEach(c => RUB_SHEETS[c].forEach(n => { RUB_OF[n] = c; }));
RUB_OF.ACCUEIL = '06';
const SHEET_META = {};
SEED.sheets.forEach(s => { SHEET_META[s.nom] = s; });
const RUB_INFO = {};
SEED.rubriques.forEach(r => { RUB_INFO[r.code] = r; });
const MODULE01 = RUB_SHEETS['01'];

/* Feuilles dont la mise en page n'est pas un tableau (aperçu de cellules à l'import) */
const FREE_LAYOUT = ['PERIODE_PAIE', 'BULLETIN', 'SIMULATION_12M', 'ADMINISTRATION_GENERALE', 'DASHBOARD_RH', 'DASHBOARD_FINANCE', 'DASHBOARD_PROJET', 'GUIDE_UTILISATION'];
const NAV_LABELS = ['↩ Accueil', '◀ Précédent', 'Suivant ▶'];

/* Méta-données des paramètres (types de saisie et contrôles) */
const PARAM_META = {
  'Societe': { kind: 'text', req: true },
  'Mois': { kind: 'calc' },
  'Annee': { kind: 'calc' },
  'CNSS Salarie': { kind: 'pct' },
  'CNSS Employeur': { kind: 'pct' },
  'BaseJoursMensuelle': { kind: 'int', min: 1, max: 31 },
  'TauxHeureSupplementaire': { kind: 'dec', dec: 2, min: 1, max: 5 },
  'Devise': { kind: 'text', req: true },
  'EmailRH': { kind: 'email' },
  'TelephoneRH': { kind: 'text' },
  'TauxIRPPIndicatif': { kind: 'pct' },
  'AMU Salarie': { kind: 'pct' },
  'AMU Employeur': { kind: 'pct' },
  'SMIG Mensuel': { kind: 'int', min: 0 },
  'TCS Active': { kind: 'yn' },
  'Seuil Alerte Contrat': { kind: 'int', min: 0, max: 365 },
  'Statut Donnees': { kind: 'text' },
  'Regime': { kind: 'text', req: true },
  'DateReference': { kind: 'calc' },
  'PaieIDActif': { kind: 'calc' },
  'PresenceParDefaut': { kind: 'yn' }
};

/* ==========================================================================
   SECTION 2 — OUTILS GÉNÉRAUX
   ========================================================================== */
const esc = s => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;').replace(/'/g, '&#39;');
const clone = o => JSON.parse(JSON.stringify(o));
const pad = (n, l = 2) => String(n).padStart(l, '0');
const hasDOM = typeof document !== 'undefined';

function nowStamp() {
  const d = new Date();
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}`;
}
function isoDate(d) { return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`; }
function fileStamp() { const d = new Date(); return `${d.getFullYear()}${pad(d.getMonth() + 1)}${pad(d.getDate())}_${pad(d.getHours())}${pad(d.getMinutes())}`; }

function fmtNum(n, dec = 0) {
  if (n === '' || n == null || isNaN(n)) return '';
  return Number(n).toLocaleString('fr-FR', { minimumFractionDigits: dec, maximumFractionDigits: dec });
}
/* Fraction → texte pourcentage "4,0 %" (au moins une décimale, comme le format Excel 0.0%) */
function fmtPct(v) {
  if (v === '' || v == null || isNaN(v)) return '';
  let t = (Number(v) * 100).toFixed(3).replace(/0+$/, '').replace(/\.$/, '');
  if (t.indexOf('.') < 0) t += '.0';
  return t.replace('.', ',') + ' %';
}
function parseNum(s) {
  if (typeof s === 'number') return s;
  const t = String(s).replace(/[\s\u00A0\u202F]/g, '').replace(',', '.');
  if (t === '' || !/^-?(\d+\.?\d*|\.\d+)$/.test(t)) return NaN;
  return parseFloat(t);
}
function parsePct(s) {
  const t = String(s).replace('%', '');
  const n = parseNum(t);
  return isNaN(n) ? NaN : Math.round(n * 1e6) / 1e8;
}
/* Valeur « libre » : nombre si convertible, sinon texte (ex. « Conditionnel ») */
function fmtFree(v) { return typeof v === 'number' ? String(v).replace('.', ',') : (v == null ? '' : String(v)); }
function parseFree(s) { const n = parseNum(s); return isNaN(n) ? String(s).trim() : n; }

function toast(msg, type = 'info', ms = 4200) {
  if (!hasDOM) return;
  const zone = document.getElementById('toast-zone');
  if (!zone) return;
  const t = document.createElement('div');
  t.className = 'toast ' + type;
  t.textContent = msg;
  zone.appendChild(t);
  setTimeout(() => { t.remove(); }, ms);
}
function confirmModal(title, message, okLabel = 'Confirmer', okClass = 'btn-orange') {
  return new Promise(resolve => {
    const zone = document.getElementById('modal-zone');
    zone.innerHTML = `<div class="modal-back"><div class="modal" role="dialog" aria-modal="true">
      <div class="m-head">${esc(title)}</div><div class="m-body">${message}</div>
      <div class="m-foot"><button class="btn btn-grey" data-m="no">Annuler</button><button class="btn ${okClass}" data-m="yes">${esc(okLabel)}</button></div></div></div>`;
    zone.querySelector('[data-m="yes"]').focus();
    zone.onclick = e => {
      const b = e.target.closest('[data-m]');
      if (!b && !e.target.classList.contains('modal-back')) return;
      zone.innerHTML = '';
      resolve(!!b && b.dataset.m === 'yes');
    };
  });
}
function downloadBlob(blob, filename) {
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = filename;
  document.body.appendChild(a);
  a.click();
  setTimeout(() => { URL.revokeObjectURL(a.href); a.remove(); }, 500);
}

/* ==========================================================================
   SECTION 3 — BASE DE DONNÉES GLOBALE ERP_DB (+ persistance localStorage)
   ========================================================================== */
let ERP_DB = null;
let SESSION = null;           // { login, nom, role }
let CURRENT = 'ACCUEIL';
let CHARTS = [];
let PAGES = {};               // pagination / recherche des grilles génériques
let STORAGE_OK = true;

const REGIME_KEYS = ['Code', 'Type', 'Population', 'Mode', 'Document', 'CnssSal', 'CnssEmp', 'Amu', 'Retenue', 'Conges', 'Primes', 'DureeMax', 'Particularites', 'Statut', 'Presence'];
const SOCIAL_KEYS = ['Regime', 'CnssSal', 'CnssEmp', 'AmuSal', 'AmuEmp', 'Statut'];

function toObjs(keys, rows) {
  return rows.map(r => { const o = {}; keys.forEach((k, i) => { o[k] = r[i] === undefined ? '' : r[i]; }); return o; });
}

/* Construit la base de démonstration à partir des données du classeur V9 */
function buildDemoDB() {
  return {
    meta: { version: 'V9', created: nowStamp(), source: 'DEMONSTRATION', importedFile: '', importedAt: '' },
    periode: { mode: 'Manuel', mois: 11, annee: 2026 },
    PARAMETRES: clone(SEED.PARAMETRES),
    RUBRIQUES_PAIE: clone(SEED.RUBRIQUES_PAIE),
    BAREMES: clone(SEED.BAREMES),
    ASSIETTES: clone(SEED.ASSIETTES),
    PARAMETRES_CONVENTION: clone(SEED.PARAMETRES_CONVENTION),
    CONVENTION_AVERTISSEMENT: SEED.CONVENTION_AVERTISSEMENT,
    BAREME_IRPP: clone(SEED.BAREME_IRPP),
    IRPP_NOTE: SEED.IRPP_NOTE,
    REGIMES: toObjs(REGIME_KEYS, clone(SEED.REGIMES)),
    REGIMES_SOCIAUX: toObjs(SOCIAL_KEYS, clone(SEED.REGIMES_SOCIAUX)),
    GENERATEUR: { population: SEED.REGIMES_TEXTES.gen_pop || 'Interne', dateEntree: String(SEED.REGIMES_TEXTES.gen_date || '2026-12-01').slice(0, 10) },
    LISTES_REFERENCE: clone(SEED.LISTES_REFERENCE),
    users: clone(SEED.users),
    roles: clone(SEED.roles),
    matrix: clone(SEED.matrix),
    accueil: { kpi: clone(SEED.accueil.kpi), statut: clone(SEED.accueil.statut) },
    audit: toObjs(SEED.AUDIT_COLS, clone(SEED.AUDIT)),
    matricules: clone(SEED.MATRICULES),
    data: buildDemoData(),
    raw: {}
  };
}

function saveDB() {
  CTX = null;                       // les index de recherche sont reconstruits après chaque enregistrement
  if (typeof localStorage === 'undefined') return false;
  try {
    localStorage.setItem(LS_KEY, JSON.stringify(ERP_DB));
    STORAGE_OK = true;
    return true;
  } catch (e) {
    STORAGE_OK = false;
    if (hasDOM) toast('Stockage local saturé : les données restent en mémoire mais ne seront pas conservées après rechargement. Exportez une sauvegarde .json.', 'warn', 7000);
    return false;
  }
}
function loadDB() {
  if (typeof localStorage === 'undefined') return null;
  try {
    const raw = localStorage.getItem(LS_KEY);
    if (!raw) return null;
    const db = JSON.parse(raw);
    return normalizeDB(db);
  } catch (e) { return null; }
}
/* Complète une base (sauvegarde ancienne ou partielle) avec les valeurs par défaut */
function normalizeDB(db) {
  const base = buildDemoDB();
  if (!db || typeof db !== 'object') return base;
  Object.keys(base).forEach(k => { if (db[k] === undefined) db[k] = base[k]; });
  if (!db.raw) db.raw = {};
  migrateData(db);
  return db;
}
function resetStorage() {
  if (typeof localStorage !== 'undefined') { try { localStorage.removeItem(LS_KEY); } catch (e) { /* ignore */ } }
  if (typeof sessionStorage !== 'undefined') { try { sessionStorage.removeItem(SS_KEY); } catch (e) { /* ignore */ } }
}

/* Journal d'audit (feuille AUDIT_LOG) */
function audit(action, module, id, oldV, newV, comment) {
  ERP_DB.audit.push({
    Horodatage: nowStamp(),
    Utilisateur: SESSION ? SESSION.login : 'système',
    Action: action,
    Module: module || '',
    Identifiant: id == null ? '' : String(id),
    AncienneValeur: oldV == null ? '' : String(oldV),
    NouvelleValeur: newV == null ? '' : String(newV),
    Commentaire: comment || ''
  });
}

/* ==========================================================================
   SECTION 4 — PARAMÈTRES, PÉRIODE DE PAIE (formules de PARAMETRES!B3:B4, B20:B21)
   ========================================================================== */
function paramRow(name) { return ERP_DB.PARAMETRES.find(p => p.Parametre === name); }
function param(name) {
  const p = paramRow(name);
  return p ? p.Valeur : undefined;
}
/* Mois / Année / DateReference / PaieIDActif sont calculés depuis PERIODE_PAIE */
function periodInfo() {
  const per = ERP_DB.periode;
  let mois = Number(per.mois) || 1;
  let annee = Number(per.annee) || new Date().getFullYear();
  if (per.mode !== 'Manuel') {
    const t = new Date();
    const ref = per.mode === 'Automatique — mois précédent' ? new Date(t.getFullYear(), t.getMonth() - 1, 1) : t;
    mois = ref.getMonth() + 1;
    annee = ref.getFullYear();
  }
  return {
    mois, annee,
    label: MONTHS[mois - 1] + ' ' + annee,
    paieId: 'PAIE-' + annee + '-' + pad(mois),
    dateRef: new Date(annee, mois, 0)               // = DATE(Annee; Mois+1; 0) : dernier jour du mois
  };
}
function calcParam(name) {
  const pi = periodInfo();
  if (name === 'Mois') return pi.mois;
  if (name === 'Annee') return pi.annee;
  if (name === 'DateReference') return isoDate(pi.dateRef);
  if (name === 'PaieIDActif') return pi.paieId;
  return undefined;
}

/* ==========================================================================
   SECTION 5 — AUTHENTIFICATION PAR CodeHash ET DROITS D'ACCÈS
   ========================================================================== */
/* Algorithme identique à la formule Excel de l'ACCUEIL :
   MOD(SOMME( CODE(MID(login & "|" & code & 24 espaces ; i ; 1)) × (i×37+11) ) ; 99991),  i = 1..24 */
function codeHash(login, code) {
  const t = (String(login) + '|' + String(code) + ' '.repeat(24)).slice(0, 24);
  let s = 0;
  for (let i = 0; i < 24; i++) s += t.charCodeAt(i) * ((i + 1) * 37 + 11);
  return s % 99991;
}
function parseDateAny(v) {
  if (!v) return null;
  if (v instanceof Date) return v;
  const m = String(v).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null;
}
/* AccesEffectif = Actif="Oui" ET StatutAcces="Actif" ET début ≤ date de référence ≤ fin */
function accesEffectif(u) {
  const ref = periodInfo().dateRef;
  const d = parseDateAny(u.DebutAcces), f = parseDateAny(u.FinAcces);
  const ok = u.Actif === 'Oui' && u.StatutAcces === 'Actif' && (!d || d <= ref) && (!f || f >= ref);
  return ok ? 'Oui' : 'Non';
}
function findUser(login) { return ERP_DB.users.find(u => u.Login === login); }

function tryLogin(login, code) {
  const u = findUser(login);
  if (!u) return { ok: false, msg: 'Identifiant inconnu — menu verrouillé' };
  if (accesEffectif(u) !== 'Oui') return { ok: false, msg: 'Accès suspendu, révoqué ou expiré — menu verrouillé' };
  const stored = Number(u.CodeHash);
  let ok = false;
  if (u.CodeHash !== '' && u.CodeHash != null && !isNaN(stored)) ok = codeHash(login, code) === stored;
  else ok = !!SEED.pins[login] && SEED.pins[login] === code;       // compte sans hash : mot de passe de démonstration
  if (!ok) return { ok: false, msg: 'Code incorrect — menu verrouillé' };
  return { ok: true, user: u };
}
function setSession(u) {
  SESSION = { login: u.Login, nom: u.NomComplet, role: u.Role };
  if (typeof sessionStorage !== 'undefined') { try { sessionStorage.setItem(SS_KEY, JSON.stringify(SESSION)); } catch (e) { /* ignore */ } }
}
function clearSession() {
  SESSION = null;
  if (typeof sessionStorage !== 'undefined') { try { sessionStorage.removeItem(SS_KEY); } catch (e) { /* ignore */ } }
}
function restoreSession() {
  if (typeof sessionStorage === 'undefined') return;
  try {
    const s = JSON.parse(sessionStorage.getItem(SS_KEY) || 'null');
    if (!s) return;
    const u = findUser(s.login);
    if (u && accesEffectif(u) === 'Oui') SESSION = { login: u.Login, nom: u.NomComplet, role: u.Role };
  } catch (e) { /* ignore */ }
}
/* Après modification des comptes : fermer la session si l'accès est retiré */
function revalidateSession() {
  if (!SESSION) return;
  const u = findUser(SESSION.login);
  if (!u || accesEffectif(u) !== 'Oui') {
    clearSession();
    toast('Votre accès a été suspendu ou révoqué : session fermée.', 'warn');
    return true;
  }
  SESSION.role = u.Role; SESSION.nom = u.NomComplet;
  return false;
}

/* Niveau d'accès (Admin / Saisie / Lecture / Aucun) de la session pour une feuille */
function levelOf(sheet) {
  if (sheet === 'ACCUEIL') return 'Lecture';
  if (!SESSION) return 'Aucun';
  const idx = ERP_DB.roles.findIndex(r => r.nom === SESSION.role);
  if (idx < 0) return 'Aucun';
  const row = ERP_DB.matrix[sheet];
  return (row && row[idx]) || 'Aucun';
}
const canOpen = sheet => sheet === 'ACCUEIL' || levelOf(sheet) !== 'Aucun';
const canEdit = sheet => { const l = levelOf(sheet); return l === 'Admin' || l === 'Saisie'; };

/* ==========================================================================
   SECTION 6 — GÉNÉRATEUR DU PROCHAIN MATRICULE
   ========================================================================== */
const MAT_RE = /^(BCT|EXT)-(\d{4})-(\d+)$/;
function matriculeList() {
  const d = ERP_DB.data && ERP_DB.data.EMPLOYES;
  if (d && d.length) return d.map(e => e.Matricule).filter(x => x);
  return ERP_DB.matricules || [];
}
/* Équivalent de : SOMMEPROD(MAX((Préfixe = "BCT"|"EXT") × NumOrdre)) + 1 */
function nextMatricule(population, dateEntree) {
  const prefix = population === 'Interne' ? 'BCT' : 'EXT';
  let max = 0;
  matriculeList().forEach(m => {
    const x = MAT_RE.exec(String(m));
    if (x && x[1] === prefix) max = Math.max(max, parseInt(x[3], 10));
  });
  const d = parseDateAny(dateEntree) || periodInfo().dateRef;
  return { prefix, next: max + 1, year: d.getFullYear(), matricule: `${prefix}-${d.getFullYear()}-${pad(max + 1, 4)}` };
}

/* ==========================================================================
   SECTION 7 — SAISIE : PARSING, VALIDATION ET ENREGISTREMENT DES MODIFICATIONS
   ========================================================================== */
const NATURES = ['Gain', 'Retenue', 'Remboursement'];
const YN = ['Oui', 'Non'];

/* Convertit la saisie brute selon le type ; renvoie { ok, value } ou { ok:false, msg } */
function parseInput(kind, raw, meta = {}) {
  const s = String(raw).trim();
  if (meta.req && s === '') return { ok: false, msg: 'Valeur obligatoire.' };
  switch (kind) {
    case 'text': return { ok: true, value: s };
    case 'email':
      if (s !== '' && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(s)) return { ok: false, msg: 'Adresse e-mail invalide.' };
      return { ok: true, value: s };
    case 'int': case 'dec': {
      if (s === '') return { ok: true, value: '' };
      const n = parseNum(s);
      if (isNaN(n)) return { ok: false, msg: 'Nombre attendu.' };
      if (kind === 'int' && !Number.isInteger(n)) return { ok: false, msg: 'Nombre entier attendu.' };
      if (meta.min != null && n < meta.min) return { ok: false, msg: 'Valeur minimale : ' + fmtNum(meta.min, kind === 'dec' ? 2 : 0) + '.' };
      if (meta.max != null && n > meta.max) return { ok: false, msg: 'Valeur maximale : ' + fmtNum(meta.max, kind === 'dec' ? 2 : 0) + '.' };
      return { ok: true, value: n };
    }
    case 'pct': {
      if (s === '') return { ok: true, value: '' };
      const n = parsePct(s);
      if (isNaN(n)) return { ok: false, msg: 'Pourcentage attendu (ex. 4 ou 17,5).' };
      if (n < 0 || n > 1) return { ok: false, msg: 'Le taux doit être compris entre 0 % et 100 %.' };
      return { ok: true, value: n };
    }
    case 'free': return { ok: true, value: s === '' ? '' : parseFree(s) };
    case 'date':
      if (s === '') return { ok: true, value: '' };
      return /^\d{4}-\d{2}-\d{2}$/.test(s) ? { ok: true, value: s } : { ok: false, msg: 'Date invalide.' };
    case 'yn': return YN.includes(s) ? { ok: true, value: s } : { ok: false, msg: 'Oui ou Non.' };
    case 'list': case 'level': return { ok: true, value: s };
    default: return { ok: true, value: s };
  }
}

/* Contrôles propres à chaque feuille (cohérence métier) */
function validateField(sheet, idx, field, value) {
  if (sheet === 'RUBRIQUES_PAIE' && field === 'Code') {
    if (!/^\d{4}$/.test(String(value))) return 'Le code rubrique comporte 4 chiffres.';
    if (ERP_DB.RUBRIQUES_PAIE.some((r, i) => i !== Number(idx) && String(r.Code) === String(value))) return 'Ce code rubrique existe déjà.';
  }
  if (sheet === 'RUBRIQUES_PAIE' && field === 'Libelle' && String(value).trim() === '') return 'Libellé obligatoire.';
  if (sheet === 'RUBRIQUES_PAIE' && field === 'Nature' && !NATURES.includes(value)) return 'Nature : Gain, Retenue ou Remboursement.';
  if (sheet === 'ASSIETTES' && field === 'RubriqueCode' && !/^\d{4}$/.test(String(value))) return 'Le code rubrique comporte 4 chiffres.';
  if (sheet === 'BAREMES') {
    const r = ERP_DB.BAREMES[idx];
    if (field === 'TrancheMax' && value !== '' && r.TrancheMin !== '' && value <= r.TrancheMin) return 'TrancheMax doit être supérieure à TrancheMin.';
    if (field === 'TrancheMin' && value !== '' && r.TrancheMax !== '' && value >= r.TrancheMax) return 'TrancheMin doit être inférieure à TrancheMax.';
  }
  if (sheet === 'BAREME_IRPP') {
    const r = ERP_DB.BAREME_IRPP[idx];
    if (field === 'Max' && value !== '' && r.Min !== '' && value <= r.Min) return 'Le maximum doit être supérieur au minimum.';
    if (field === 'Min' && value !== '' && r.Max !== '' && value >= r.Max) return 'Le minimum doit être inférieur au maximum.';
  }
  if (sheet === 'LISTE') {
    if (String(value).trim() === '') return 'Valeur vide : utilisez ✕ pour supprimer.';
    const list = ERP_DB.LISTES_REFERENCE[idx] || [];
    if (list.some((x, k) => k !== Number(field) && String(x).toLowerCase() === String(value).toLowerCase())) return 'Cette valeur existe déjà dans la liste.';
  }
  if (sheet === 'MATRIX' && idx === 'ADMIN_ACCES' && SESSION) {
    const own = ERP_DB.roles.findIndex(r => r.nom === SESSION.role);
    if (own === Number(field) && value !== 'Admin') return 'Vous ne pouvez pas retirer votre propre droit d\'administration sur ADMIN_ACCES.';
  }
  if (sheet === 'UTILISATEURS' && field === 'Role' && !ERP_DB.roles.some(r => r.nom === value)) return 'Rôle inconnu.';
  if (sheet === 'UTILISATEURS' && field === 'CodeHash' && value !== '' && (value < 0 || value > 99990)) return 'CodeHash compris entre 0 et 99990.';
  return null;
}

/* Cible de modification : renvoie l'objet et le champ réellement modifiés */
function editTarget(sheet, idx, field) {
  const db = ERP_DB;
  switch (sheet) {
    case 'PARAMETRES': return { obj: db.PARAMETRES[idx], field: 'Valeur', id: db.PARAMETRES[idx] && db.PARAMETRES[idx].Parametre };
    case 'RUBRIQUES_PAIE': return { obj: db.RUBRIQUES_PAIE[idx], field, id: db.RUBRIQUES_PAIE[idx] && db.RUBRIQUES_PAIE[idx].Code };
    case 'BAREMES': return { obj: db.BAREMES[idx], field, id: 'tranche ' + (Number(idx) + 1) };
    case 'ASSIETTES': return { obj: db.ASSIETTES[idx], field, id: db.ASSIETTES[idx] && db.ASSIETTES[idx].RubriqueCode };
    case 'PARAMETRES_CONVENTION': return { obj: db.PARAMETRES_CONVENTION[idx], field, id: db.PARAMETRES_CONVENTION[idx] && db.PARAMETRES_CONVENTION[idx].Parametre };
    case 'BAREME_IRPP': return { obj: db.BAREME_IRPP[idx], field, id: 'tranche ' + (Number(idx) + 1) };
    case 'REGIMES': return { obj: db.REGIMES[idx], field, id: db.REGIMES[idx] && db.REGIMES[idx].Code };
    case 'REGIMES_SOCIAUX': return { obj: db.REGIMES_SOCIAUX[idx], field, id: db.REGIMES_SOCIAUX[idx] && db.REGIMES_SOCIAUX[idx].Regime };
    case 'GENERATEUR': return { obj: db.GENERATEUR, field, id: 'matricule' };
    case 'PERIODE': return { obj: db.periode, field, id: 'période de paie' };
    case 'UTILISATEURS': { const u = db.users.find(x => x.UtilisateurID === idx); return { obj: u, field, id: u && u.Login }; }
    case 'LISTE': return { obj: db.LISTES_REFERENCE[idx], field: Number(field), id: idx };
    case 'MATRIX': return { obj: db.matrix[idx], field: Number(field), id: idx + ' / ' + ((db.roles[Number(field)] || {}).nom || '') };
    default: return { obj: null };
  }
}
const AUDIT_SHEET = { REGIMES: 'REGIMES_PERSONNEL', REGIMES_SOCIAUX: 'REGIMES_PERSONNEL', GENERATEUR: 'REGIMES_PERSONNEL', PERIODE: 'PERIODE_PAIE', LISTE: 'LISTES_REFERENCE', MATRIX: 'ADMIN_ACCES' };

/* Applique une modification : validation, audit, sauvegarde. Renvoie { ok, msg, value } */
function applyEdit(sheet, idx, field, kind, raw, meta) {
  const owner = AUDIT_SHEET[sheet] || sheet;
  if (!canEdit(owner)) return { ok: false, msg: 'Droit insuffisant : feuille en lecture seule pour votre rôle.' };
  const t = editTarget(sheet, idx, field);
  if (!t.obj) return { ok: false, msg: 'Élément introuvable.' };
  const pr = parseInput(kind, raw, meta || {});
  if (!pr.ok) return pr;
  const err = validateField(sheet, idx, t.field, pr.value);
  if (err) return { ok: false, msg: err };
  const old = t.obj[t.field];
  if (old === pr.value) return { ok: true, value: pr.value, same: true };
  t.obj[t.field] = pr.value;
  audit('Modification', owner, t.id, old, pr.value, t.field);
  saveDB();
  return { ok: true, value: pr.value, old };
}

/* ==========================================================================
   SECTION 8 — COMPOSANTS D'INTERFACE
   ========================================================================== */
const isoToFr = s => { const m = String(s || '').match(/^(\d{4})-(\d{2})-(\d{2})(.*)$/); return m ? `${m[3]}/${m[2]}/${m[1]}${m[4]}` : (s == null ? '' : s); };
const dot = (type, text) => `<span class="dot dot-${type}">${type === 'ok' ? '●' : type === 'warn' ? '◆' : '▲'}</span>${text == null ? '' : text}`;

/* Texte affiché dans un champ selon son type */
function shown(kind, v, o = {}) {
  if (v === '' || v == null) return '';
  if (kind === 'int') return fmtNum(v, 0);
  if (kind === 'dec') return fmtNum(v, o.dec == null ? 2 : o.dec);
  if (kind === 'pct') return fmtPct(v);
  if (kind === 'free') return fmtFree(v);
  return String(v);
}

/* Champ de saisie (fond jaune) ; passe en lecture seule si !o.editable */
function ctl(s, i, f, k, v, o = {}) {
  const dis = o.editable ? '' : ' disabled';
  const meta = o.meta ? ` data-m="${esc(JSON.stringify(o.meta))}"` : '';
  const a = `data-s="${esc(s)}" data-i="${esc(i)}" data-f="${esc(f)}" data-k="${k}"${meta}`;
  const num = (k === 'int' || k === 'dec' || k === 'pct' || k === 'free') ? 'num' : '';
  const cls = ['in', o.numeric === false ? '' : num, o.cls || ''].join(' ').replace(/\s+/g, ' ').trim();
  if (k === 'yn' || k === 'list') {
    let opts = k === 'yn' ? YN : (o.opts || []);
    if (v !== '' && v != null && !opts.includes(v)) opts = opts.concat([v]);
    return `<select class="${cls}" ${a}${dis}>${o.blank ? '<option value=""></option>' : ''}${opts.map(x => `<option value="${esc(x)}"${x === v ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select>`;
  }
  if (k === 'level') return `<select class="${cls} center lv-${esc(v)}" ${a}${dis}>${LEVELS.map(x => `<option${x === v ? ' selected' : ''}>${x}</option>`).join('')}</select>`;
  if (k === 'date') return `<input type="date" class="${cls}" ${a} value="${esc(v || '')}"${dis}>`;
  return `<input type="text" class="${cls}" ${a} value="${esc(shown(k, v, o))}"${dis}${o.ph ? ` placeholder="${esc(o.ph)}"` : ''} autocomplete="off">`;
}
const inCell = (s, i, f, k, v, o = {}) => `<td class="cell-in">${ctl(s, i, f, k, v, o)}</td>`;
const calcCell = (html, cls = '', attr = '') => `<td class="cell-calc ${cls}" ${attr}>${html}</td>`;

function sheetBanner(name) {
  const r = RUB_OF[name];
  const meta = SHEET_META[name] || { intitule: '' };
  return `<div class="sheet-banner" style="background:${RUB_COLORS[r]}"><h2>${esc(name)} <span style="font-weight:400;font-size:15px">— ${esc(meta.intitule)}</span></h2>
    <span class="tag">${r} • ${esc(RUB_INFO[r].titre)}</span></div>`;
}
const sheetSub = text => `<div class="sheet-sub">${esc(text)}</div>`;
function legendHtml(editable) {
  return `<div class="legend"><span><i class="sw in"></i>Saisie modifiable</span><span><i class="sw calc"></i>Calculé (lecture seule)</span>
    <span>${dot('ok', 'conforme / validé')}</span><span>${dot('warn', 'à surveiller / en attente')}</span><span>${dot('bad', 'bloquant / erreur')}</span>
    ${editable ? '' : '<span class="chip warn">Mode Lecture : champs de saisie verrouillés</span>'}</div>`;
}
const wrapMode = (ed, html) => `<div class="${ed ? '' : 'readonly-mode'}">${html}</div>`;
const delBtn = (s, i) => `<td class="row-actions"><button class="icon-btn" data-act="del-row" data-s="${s}" data-i="${i}" title="Supprimer la ligne">✕</button></td>`;
const addBtn = (s, label) => `<div style="padding:10px 14px"><button class="btn btn-teal btn-small" data-act="add-row" data-s="${s}">＋ ${esc(label)}</button></div>`;

/* ==========================================================================
   SECTION 9 — MODULE 01 • PARAMÉTRAGE : LES 8 FEUILLES
   ========================================================================== */
/* ---- 1. PARAMETRES ---- */
function viewParametres() {
  const ed = canEdit('PARAMETRES');
  const rows = ERP_DB.PARAMETRES.map((p, i) => {
    const m = PARAM_META[p.Parametre] || { kind: 'text' };
    let cell;
    if (m.kind === 'calc') {
      const v = calcParam(p.Parametre);
      cell = `<td class="cell-calc pval"><span data-calc="param-${esc(p.Parametre)}">${p.Parametre === 'DateReference' ? isoToFr(v) : esc(v)}</span></td>`;
    } else cell = `<td class="cell-in pval">${ctl('PARAMETRES', i, 'Valeur', m.kind, p.Valeur, { editable: ed, meta: m })}</td>`;
    return `<tr><td class="pname">${esc(p.Parametre)}</td>${cell}<td class="pcomment">${esc(p.Commentaire)}</td></tr>`;
  }).join('');
  return sheetBanner('PARAMETRES') + sheetSub('Paramètres généraux de la société et de la paie — taux, seuils, devise et régime.') + legendHtml(ed) +
    `<div class="notice info">${esc(SEED.PARAMETRES_NOTE)}
      <button class="btn btn-teal btn-small" data-go="PERIODE_PAIE" style="margin-left:8px">Ouvrir PERIODE_PAIE</button></div>` +
    wrapMode(ed, `<div class="panel no-pad"><div class="panel-body"><div class="table-wrap"><table class="xl param-grid">
      <thead><tr><th style="width:230px">Paramètre</th><th style="width:340px">Valeur</th><th>Commentaire</th></tr></thead><tbody>${rows}</tbody></table></div></div></div>`);
}

/* ---- 2. RUBRIQUES_PAIE ---- */
function viewRubriques() {
  const ed = canEdit('RUBRIQUES_PAIE');
  const list = ERP_DB.RUBRIQUES_PAIE;
  const rows = list.map((r, i) => `<tr>${inCell('RUBRIQUES_PAIE', i, 'Code', 'text', r.Code, { editable: ed, cls: 'center', numeric: false })}
    ${inCell('RUBRIQUES_PAIE', i, 'Libelle', 'text', r.Libelle, { editable: ed, numeric: false })}
    ${inCell('RUBRIQUES_PAIE', i, 'Nature', 'list', r.Nature, { editable: ed, opts: NATURES })}
    ${calcCell(`<span class="chip ${r.Nature === 'Retenue' ? 'bad' : r.Nature === 'Gain' ? 'ok' : 'warn'}">${r.Nature === 'Retenue' ? '− retenue' : r.Nature === 'Gain' ? '+ gain' : '± remboursement'}</span>`, 'center')}
    ${ed ? delBtn('RUBRIQUES_PAIE', i) : ''}</tr>`).join('');
  const cnt = n => list.filter(r => r.Nature === n).length;
  return sheetBanner('RUBRIQUES_PAIE') + sheetSub('Catalogue des rubriques utilisées dans les mouvements et les bulletins de paie (gains, retenues, remboursements).') + legendHtml(ed) +
    wrapMode(ed, `<div class="panel no-pad"><div class="panel-head"><span>Rubriques de paie</span><span class="chip grey">${list.length} rubriques · ${cnt('Gain')} gains · ${cnt('Retenue')} retenues · ${cnt('Remboursement')} remboursement(s)</span></div>
      <div class="panel-body"><div class="table-wrap"><table class="xl"><thead><tr><th style="width:110px">Code</th><th>Libelle</th><th style="width:170px">Nature</th><th style="width:150px" class="calc">Sens (calculé)</th>${ed ? '<th></th>' : ''}</tr></thead>
      <tbody>${rows}</tbody></table></div>${ed ? addBtn('RUBRIQUES_PAIE', 'Ajouter une rubrique') : ''}</div></div>`);
}

/* ---- 3. BAREMES ---- */
function baremeCoherence(list, i, minK, maxK) {
  const r = list[i];
  if (r[maxK] !== '' && r[minK] !== '' && Number(r[maxK]) <= Number(r[minK])) return dot('bad', 'Max ≤ Min');
  if (i > 0) {
    const prev = list[i - 1];
    if (prev[maxK] === '') return dot('warn', 'Tranche précédente ouverte');
    if (Number(r[minK]) !== Number(prev[maxK]) + 1) return dot('warn', 'Rupture avec la tranche précédente');
  }
  return dot('ok', 'Contigu');
}
function viewBaremes() {
  const ed = canEdit('BAREMES');
  const list = ERP_DB.BAREMES;
  const rows = list.map((r, i) => `<tr>${inCell('BAREMES', i, 'TrancheMin', 'int', r.TrancheMin, { editable: ed })}${inCell('BAREMES', i, 'TrancheMax', 'int', r.TrancheMax, { editable: ed })}
    ${inCell('BAREMES', i, 'Taux', 'pct', r.Taux, { editable: ed })}${inCell('BAREMES', i, 'Deduction', 'int', r.Deduction, { editable: ed })}
    ${inCell('BAREMES', i, 'Commentaire', 'text', r.Commentaire, { editable: ed, numeric: false })}${inCell('BAREMES', i, 'Actif', 'yn', r.Actif, { editable: ed, cls: 'center' })}
    ${calcCell(baremeCoherence(list, i, 'TrancheMin', 'TrancheMax'), '', `data-calc="coh-bar-${i}"`)}${ed ? delBtn('BAREMES', i) : ''}</tr>`).join('');
  return sheetBanner('BAREMES') + sheetSub('Barème mensuel indicatif (démonstration) : tranches, taux et déduction — à remplacer par le barème officiel validé.') + legendHtml(ed) +
    wrapMode(ed, `<div class="panel no-pad"><div class="panel-head"><span>Tranches du barème</span><span class="chip grey">${list.length} tranches</span></div><div class="panel-body">
      <div class="table-wrap"><table class="xl"><thead><tr><th>TrancheMin</th><th>TrancheMax</th><th>Taux</th><th>Deduction</th><th>Commentaire</th><th>Actif</th><th class="calc">Contrôle (calculé)</th>${ed ? '<th></th>' : ''}</tr></thead>
      <tbody>${rows}</tbody></table></div>${ed ? addBtn('BAREMES', 'Ajouter une tranche') : ''}</div></div>`) +
    `<div class="panel"><div class="panel-head">Taux appliqué par tranche</div><div class="chart-box"><canvas id="chartBareme"></canvas></div></div>`;
}

/* ---- 4. ASSIETTES ---- */
function viewAssiettes() {
  const ed = canEdit('ASSIETTES');
  const list = ERP_DB.ASSIETTES;
  const codes = ERP_DB.RUBRIQUES_PAIE.map(r => String(r.Code));
  const rows = list.map((r, i) => `<tr>${inCell('ASSIETTES', i, 'RubriqueCode', 'text', r.RubriqueCode, { editable: ed, cls: 'center', numeric: false })}
    ${inCell('ASSIETTES', i, 'LibelleAssiette', 'text', r.LibelleAssiette, { editable: ed, numeric: false })}
    ${inCell('ASSIETTES', i, 'SoumisCNSS', 'yn', r.SoumisCNSS, { editable: ed, cls: 'center' })}${inCell('ASSIETTES', i, 'SoumisIRPP', 'yn', r.SoumisIRPP, { editable: ed, cls: 'center' })}
    ${inCell('ASSIETTES', i, 'SoumisChargesPatronales', 'yn', r.SoumisChargesPatronales, { editable: ed, cls: 'center' })}
    ${inCell('ASSIETTES', i, 'Commentaire', 'text', r.Commentaire, { editable: ed, numeric: false })}
    ${calcCell(codes.includes(String(r.RubriqueCode)) ? dot('ok', 'Rubrique connue') : dot('warn', 'Code absent de RUBRIQUES_PAIE'), '', `data-calc="ass-${i}"`)}${ed ? delBtn('ASSIETTES', i) : ''}</tr>`).join('');
  return sheetBanner('ASSIETTES') + sheetSub('Assiettes de cotisation : pour chaque rubrique, soumission à la CNSS, à l\'IRPP et aux charges patronales.') + legendHtml(ed) +
    wrapMode(ed, `<div class="panel no-pad"><div class="panel-head"><span>Assiettes par rubrique</span><span class="chip grey">${list.length} assiettes</span></div><div class="panel-body">
      <div class="table-wrap"><table class="xl"><thead><tr><th>RubriqueCode</th><th>LibelleAssiette</th><th>SoumisCNSS</th><th>SoumisIRPP</th><th>SoumisChargesPatronales</th><th>Commentaire</th><th class="calc">Rubrique (calculé)</th>${ed ? '<th></th>' : ''}</tr></thead>
      <tbody>${rows}</tbody></table></div>${ed ? addBtn('ASSIETTES', 'Ajouter une assiette') : ''}</div></div>`);
}

/* ---- 5. PARAMETRES_CONVENTION ---- */
const CONV_STATUTS = ['À vérifier', 'Validé'];
function viewConvention() {
  const ed = canEdit('PARAMETRES_CONVENTION');
  const rows = ERP_DB.PARAMETRES_CONVENTION.map((r, i) => `<tr><td class="ro" style="font-weight:700;color:var(--navy);background:#E8ECF1">${esc(r.Parametre)}</td>
    ${inCell('PARAMETRES_CONVENTION', i, 'Valeur', 'free', r.Valeur, { editable: ed, cls: 'center' })}
    ${inCell('PARAMETRES_CONVENTION', i, 'Unite', 'text', r.Unite, { editable: ed, numeric: false })}
    ${inCell('PARAMETRES_CONVENTION', i, 'Statut', 'list', r.Statut, { editable: ed, opts: CONV_STATUTS })}
    ${calcCell(r.Statut === 'Validé' ? dot('ok', 'Validé') : dot('warn', 'À valider'), 'center')}
    ${inCell('PARAMETRES_CONVENTION', i, 'Reference', 'text', r.Reference, { editable: ed, numeric: false })}</tr>`).join('');
  const nv = ERP_DB.PARAMETRES_CONVENTION.filter(r => r.Statut === 'Validé').length;
  return sheetBanner('PARAMETRES_CONVENTION') + sheetSub('Convention collective interprofessionnelle du Togo 2026 — paramètres étudiés, à valider article par article.') + legendHtml(ed) +
    `<div class="notice warn"><strong>AVERTISSEMENT</strong> — ${esc(ERP_DB.CONVENTION_AVERTISSEMENT)}</div>` +
    wrapMode(ed, `<div class="panel no-pad"><div class="panel-head"><span>Règles conventionnelles</span><span class="chip ${nv === ERP_DB.PARAMETRES_CONVENTION.length ? 'ok' : 'warn'}">${nv} / ${ERP_DB.PARAMETRES_CONVENTION.length} validées</span></div><div class="panel-body">
      <div class="table-wrap"><table class="xl"><thead><tr><th style="min-width:330px">Paramètre conventionnel</th><th>Valeur étudiée</th><th>Unité / règle</th><th>Statut validation</th><th class="calc">Pastille (calculée)</th><th style="min-width:320px">Référence / commentaire</th></tr></thead>
      <tbody>${rows}</tbody></table></div></div></div>`);
}

/* ---- 6. BAREME_IRPP ---- */
const IRPP_STATUTS = ['À valider', 'Validé'];
function viewIrpp() {
  const ed = canEdit('BAREME_IRPP');
  const list = ERP_DB.BAREME_IRPP;
  const rows = list.map((r, i) => `<tr>${inCell('BAREME_IRPP', i, 'Min', 'int', r.Min, { editable: ed })}${inCell('BAREME_IRPP', i, 'Max', 'int', r.Max, { editable: ed })}
    ${inCell('BAREME_IRPP', i, 'Taux', 'pct', r.Taux, { editable: ed })}${inCell('BAREME_IRPP', i, 'Statut', 'list', r.Statut, { editable: ed, opts: IRPP_STATUTS })}
    ${inCell('BAREME_IRPP', i, 'Note', 'text', r.Note, { editable: ed, numeric: false })}
    ${calcCell(baremeCoherence(list, i, 'Min', 'Max'), '', `data-calc="coh-irpp-${i}"`)}</tr>`).join('');
  return sheetBanner('BAREME_IRPP') + sheetSub('Barème annuel de l\'IRPP reproduit du dossier de conception — taux étudiés, à valider.') + legendHtml(ed) +
    `<div class="notice bad"><strong>IMPORTANT</strong> — ${esc(ERP_DB.IRPP_NOTE)}</div>` +
    wrapMode(ed, `<div class="panel no-pad"><div class="panel-head"><span>Tranches annuelles</span><span class="chip grey">${list.length} tranches</span></div><div class="panel-body">
      <div class="table-wrap"><table class="xl"><thead><tr><th>Tranche annuelle - minimum</th><th>Tranche annuelle - maximum</th><th>Taux étudié</th><th>Statut</th><th style="min-width:300px">Note</th><th class="calc">Contrôle (calculé)</th></tr></thead>
      <tbody>${rows}</tbody></table></div></div></div>`) +
    `<div class="panel"><div class="panel-head">Taux marginal par tranche annuelle</div><div class="chart-box"><canvas id="chartIrpp"></canvas></div></div>`;
}

/* ---- 7. REGIMES_PERSONNEL ---- */
function viewRegimes() {
  const ed = canEdit('REGIMES_PERSONNEL');
  const T = SEED.REGIMES_TEXTES;
  const cols = SEED.REGIMES_COLS;
  const r1 = ERP_DB.REGIMES.map((r, i) => `<tr><td class="ro center" style="background:#E8ECF1;font-weight:700;color:var(--navy)">${esc(r.Code)}</td>
    ${inCell('REGIMES', i, 'Type', 'text', r.Type, { editable: ed, numeric: false })}
    ${inCell('REGIMES', i, 'Population', 'list', r.Population, { editable: ed, opts: ['Interne', 'Externe'] })}
    ${inCell('REGIMES', i, 'Mode', 'text', r.Mode, { editable: ed, numeric: false })}
    ${inCell('REGIMES', i, 'Document', 'text', r.Document, { editable: ed, numeric: false })}
    ${['CnssSal', 'CnssEmp', 'Amu'].map(k => inCell('REGIMES', i, k, 'yn', r[k], { editable: ed, cls: 'center' })).join('')}
    ${inCell('REGIMES', i, 'Retenue', 'pct', r.Retenue, { editable: ed })}
    ${['Conges', 'Primes'].map(k => inCell('REGIMES', i, k, 'yn', r[k], { editable: ed, cls: 'center' })).join('')}
    ${inCell('REGIMES', i, 'DureeMax', 'int', r.DureeMax, { editable: ed })}
    ${inCell('REGIMES', i, 'Particularites', 'text', r.Particularites, { editable: ed, numeric: false })}
    ${inCell('REGIMES', i, 'Statut', 'list', r.Statut, { editable: ed, opts: ['À VALIDER', 'VALIDÉ'] })}
    ${inCell('REGIMES', i, 'Presence', 'yn', r.Presence, { editable: ed, cls: 'center' })}</tr>`).join('');
  const widths = [70, 190, 110, 230, 170, 80, 80, 70, 100, 80, 90, 90, 420, 110, 130];
  const head1 = cols.map((c, i) => `<th style="min-width:${widths[i]}px">${esc(c)}</th>`).join('');
  const r2 = ERP_DB.REGIMES_SOCIAUX.map((r, i) => {
    const linked = i === 0;       // CNSS TOGO : taux liés à PARAMETRES
    const f = (k, pk) => linked ? calcCell(esc(fmtPct(param(pk))), 'num', `data-calc="social-${k}"`) : inCell('REGIMES_SOCIAUX', i, k, 'pct', r[k], { editable: ed });
    return `<tr><td class="ro" style="background:#E8ECF1;font-weight:700;color:var(--navy)">${esc(r.Regime)}</td>${f('CnssSal', 'CNSS Salarie')}${f('CnssEmp', 'CNSS Employeur')}${f('AmuSal', 'AMU Salarie')}${f('AmuEmp', 'AMU Employeur')}
      ${linked ? calcCell(esc(r.Statut), '') : inCell('REGIMES_SOCIAUX', i, 'Statut', 'text', r.Statut, { editable: ed, numeric: false })}</tr>`;
  }).join('');
  const g = ERP_DB.GENERATEUR;
  const gen = nextMatricule(g.population, g.dateEntree);
  const matBlock = `<div class="mat-text"><p>${esc(T.mat_1)}</p><p>${esc(T.mat_2)}</p><p>${esc(T.mat_3)}</p><p>${esc(T.mat_4)}</p></div>`;
  return sheetBanner('REGIMES_PERSONNEL') + sheetSub(T.aide) + legendHtml(ed) +
    wrapMode(ed, `<div class="panel no-pad"><div class="panel-head"><span>${esc(T.titre)}</span><span class="chip grey">${ERP_DB.REGIMES.length} régimes</span></div><div class="panel-body">
      <div class="table-wrap"><table class="xl"><thead><tr>${head1}</tr></thead><tbody>${r1}</tbody></table></div></div></div>
    <div class="panel no-pad"><div class="panel-head">${esc(T.sociaux)}</div><div class="panel-body">
      <div class="table-wrap"><table class="xl"><thead><tr><th style="min-width:200px">Régime social</th><th>CNSS salarié</th><th>CNSS employeur</th><th>AMU salarié</th><th>AMU employeur</th><th style="min-width:380px">Statut / commentaire</th></tr></thead><tbody>${r2}</tbody></table></div></div></div>
    <div class="panel"><div class="panel-head">${esc(T.mat_titre)}</div><div class="panel-body">${matBlock}</div></div>
    <div class="panel"><div class="panel-head">${esc(T.gen_titre)}</div><div class="panel-body">
      <div class="matricule-box">
        <div class="lbl">Population</div><div>${ctl('GENERATEUR', 'g', 'population', 'list', g.population, { editable: ed, opts: ['Interne', 'Externe'], cls: 'center' })}</div>
        <div class="lbl">Date d'entrée</div><div>${ctl('GENERATEUR', 'g', 'dateEntree', 'date', g.dateEntree, { editable: ed })}</div>
        <div class="lbl">Prochain n°</div><div><span class="calc-field center" data-calc="gen-num">${gen.next}</span></div>
        <div class="lbl">Matricule proposé</div><div><span class="calc-field center matricule-result" data-calc="gen-mat">${esc(gen.matricule)}</span></div>
      </div>
      <p class="foot-note">${esc(T.gen_aide)} <button class="btn btn-teal btn-small" data-act="copy-mat" type="button">📋 Copier le matricule</button></p>
      <p class="foot-note">Basé sur ${matriculeList().length} matricules existants (${ERP_DB.raw.EMPLOYES ? 'feuille EMPLOYES importée' : 'référentiel du classeur V9'}).</p></div></div>`);
}

/* ---- 8. LISTES_REFERENCE ---- */
function viewListes() {
  const ed = canEdit('LISTES_REFERENCE');
  const cols = Object.keys(ERP_DB.LISTES_REFERENCE).map(name => {
    const items = ERP_DB.LISTES_REFERENCE[name].map((v, i) => `<div class="lc-item">${ctl('LISTE', name, i, 'text', v, { editable: ed, numeric: false })}
      ${ed ? `<button class="icon-btn" data-act="del-list" data-l="${esc(name)}" data-i="${i}" title="Supprimer">✕</button>` : ''}</div>`).join('');
    const add = ed ? `<div class="lc-add"><input type="text" placeholder="Nouvelle valeur…" data-newlist="${esc(name)}" maxlength="80"><button class="btn btn-teal btn-small" data-act="add-list" data-l="${esc(name)}">＋</button></div>` : '';
    return `<div class="list-col"><div class="lc-head">${esc(name)} <span style="opacity:.75;font-weight:400">(${ERP_DB.LISTES_REFERENCE[name].length})</span></div>${items}${add}</div>`;
  }).join('');
  return sheetBanner('LISTES_REFERENCE') + sheetSub(SEED.LISTES_TEXTE.aide) + legendHtml(ed) + wrapMode(ed, `<div class="lists-grid">${cols}</div>`);
}

/* ==========================================================================
   SECTION 10 — PÉRIODE DE PAIE (pilote Mois / Année de PARAMETRES)
   ========================================================================== */
function periodPanel() {
  const ed = canEdit('PERIODE_PAIE');
  const pi = periodInfo();
  const per = ERP_DB.periode;
  const circuit = (ERP_DB.accueil.statut.circuit || '').split(':').pop().trim();
  const manual = per.mode === 'Manuel';
  return `<div class="panel"><div class="panel-head">1.  PÉRIODE ACTIVE ET MODE D'ACTIVATION</div><div class="panel-body ${ed ? '' : 'readonly-mode'}">
    <div class="period-box">
      <div class="lbl">Mode d'activation du mois</div><div>${ctl('PERIODE', 'p', 'mode', 'list', per.mode, { editable: ed, opts: ['Manuel', 'Automatique — mois en cours', 'Automatique — mois précédent'] })}</div>
      <div class="help">Manuel : vous choisissez le mois ci-dessous. Automatique : le mois suit la date du jour.</div>
      <div class="lbl">Mois manuel (1 à 12)</div><div>${ctl('PERIODE', 'p', 'mois', 'int', per.mois, { editable: ed, meta: { min: 1, max: 12 }, cls: 'center' })}</div>
      <div class="help">Utilisé seulement en mode Manuel. Pour ouvrir décembre : saisir 12.</div>
      <div class="lbl">Année manuelle</div><div>${ctl('PERIODE', 'p', 'annee', 'int', per.annee, { editable: ed, meta: { min: 2000, max: 2100 }, cls: 'center' })}</div>
      <div class="help">Utilisée seulement en mode Manuel.</div>
      <div class="lbl">Période active (résultat)</div><div><span class="calc-field center" data-calc="pi-label">${esc(pi.label)}</span></div>
      <div class="help">Pilote CALCUL_PAIE, les états, les bulletins et tous les tableaux de bord.</div>
      <div class="lbl">Identifiant de paie actif</div><div><span class="calc-field center" data-calc="pi-id">${esc(pi.paieId)}</span></div>
      <div class="help">Clé du circuit de validation (VALIDATIONS_PAIE) et de PAIE_ENTETE.</div>
      <div class="lbl">Statut du circuit de validation</div><div><span class="calc-field center">${esc(circuit)}</span></div>
      <div class="help">APPROUVÉ quand les 6 étapes sont approuvées ; BLOQUÉ si une étape est refusée.</div>
    </div>${manual ? '' : '<p class="foot-note">Mode automatique actif : le mois et l\'année manuels sont ignorés.</p>'}</div></div>`;
}

/* ==========================================================================
   SECTION 11 — FEUILLES NON ENCORE DÉVELOPPÉES : ÉCRAN D'ATTENTE / DONNÉES IMPORTÉES
   ========================================================================== */
const cellText = v => {
  if (v == null || v === '') return '';
  if (typeof v === 'boolean') return v ? 'Oui' : 'Non';
  if (typeof v === 'number') return (Number.isInteger(v) && v >= 1900 && v <= 2100) ? String(v) : fmtNum(v, Number.isInteger(v) ? 0 : 2);
  return isoToFr(String(v));
};
const isNumCell = v => typeof v === 'number';

function gridHtml(name, headers, rows, opts = {}) {
  const st = PAGES[name] || (PAGES[name] = { q: '', p: 0 });
  const q = st.q.trim().toLowerCase();
  const filtered = q ? rows.filter(r => r.some(c => String(c == null ? '' : c).toLowerCase().includes(q))) : rows;
  const size = 100;
  const pages = Math.max(1, Math.ceil(filtered.length / size));
  if (st.p >= pages) st.p = pages - 1;
  const slice = filtered.slice(st.p * size, st.p * size + size);
  const body = slice.map(r => `<tr>${headers.map((h, i) => `<td class="ro ${isNumCell(r[i]) ? 'num' : ''}">${esc(opts.fmt ? opts.fmt(h, r[i], r) : cellText(r[i]))}</td>`).join('')}</tr>`).join('');
  return `<div class="panel no-pad"><div class="panel-head"><span>${esc(opts.title || 'Données')}</span>
    <span style="display:flex;gap:8px;align-items:center"><span class="chip grey">${fmtNum(filtered.length)} ligne(s)</span>
    <input type="search" class="in" style="width:200px;padding:4px 8px;min-height:26px;background:#fff;color:var(--txt)" placeholder="Rechercher…" value="${esc(st.q)}" data-act="grid-search" data-g="${esc(name)}"></span></div>
    <div class="panel-body"><div class="table-wrap"><table class="xl"><thead><tr>${headers.map(h => `<th>${esc(h)}</th>`).join('')}</tr></thead><tbody>${body || `<tr><td class="ro" colspan="${headers.length}">Aucune ligne.</td></tr>`}</tbody></table></div>
    ${pages > 1 ? `<div style="padding:8px 14px;display:flex;gap:8px;align-items:center"><button class="btn btn-grey btn-small" data-act="grid-page" data-g="${esc(name)}" data-d="-1" ${st.p === 0 ? 'disabled' : ''}>◀</button>
      <span>Page ${st.p + 1} / ${pages}</span><button class="btn btn-grey btn-small" data-act="grid-page" data-g="${esc(name)}" data-d="1" ${st.p >= pages - 1 ? 'disabled' : ''}>▶</button></div>` : ''}</div></div>`;
}
function previewHtml(name, raw) {
  const rows = raw.rows;
  const body = rows.map(r => `<tr>${r.map(c => `<td class="ro ${isNumCell(c) ? 'num' : ''}" style="white-space:nowrap">${esc(cellText(c))}</td>`).join('')}</tr>`).join('');
  return `<div class="panel no-pad"><div class="panel-head"><span>Aperçu des cellules importées</span><span class="chip grey">${rows.length} ligne(s) · mise en page libre</span></div>
    <div class="panel-body"><div class="table-wrap"><table class="xl"><tbody>${body}</tbody></table></div></div></div>`;
}
function waitingHtml(name) {
  const r = RUB_OF[name];
  return `<div class="panel"><div class="waiting"><div class="w-icon">🧩</div><h3>Module prêt à être activé à l'étape suivante</h3>
    <p>La feuille <strong>${esc(name)}</strong> (${esc((SHEET_META[name] || {}).intitule || '')}) fait partie de la rubrique ${r} • ${esc(RUB_INFO[r].titre)}.</p>
    <p>Pour afficher ses données dès maintenant, importez votre classeur Excel V9 avec le bouton <strong>📥 Importer Excel (.xlsx)</strong>.</p></div></div>`;
}
function genericBody(name) {
  const raw = ERP_DB.raw[name];
  if (!raw) return waitingHtml(name);
  if (raw.layout === 'free') return previewHtml(name, raw);
  return gridHtml(name, raw.headers, raw.rows, { title: 'Données importées du classeur' }) + `<p class="foot-note">Affichage en lecture seule — l'édition de cette feuille sera activée à l'étape suivante. Importé le ${esc(isoToFr(raw.importedAt || ''))}.</p>`;
}

/* ---- AUDIT_LOG ---- */
function viewAudit() {
  const cols = SEED.AUDIT_COLS;
  const rows = ERP_DB.audit.slice().reverse().map(a => cols.map(c => a[c]));
  return sheetBanner('AUDIT_LOG') + sheetSub('Journal d\'audit : connexions, imports, exports et modifications — le plus récent en premier.') +
    gridHtml('AUDIT_LOG', cols, rows, { title: 'Journal des actions' });
}

/* ---- UTILISATEURS ---- */
function viewUtilisateurs() {
  const ed = canEdit('UTILISATEURS');
  const roles = ERP_DB.roles.map(r => r.nom);
  const rows = ERP_DB.users.map(u => `<tr><td class="ro">${esc(u.UtilisateurID)}</td><td class="ro">${esc(u.NomComplet)}</td><td class="ro" style="font-weight:700">${esc(u.Login)}</td>
    ${inCell('UTILISATEURS', u.UtilisateurID, 'Role', 'list', u.Role, { editable: ed, opts: roles })}
    ${inCell('UTILISATEURS', u.UtilisateurID, 'Actif', 'yn', u.Actif, { editable: ed, cls: 'center' })}
    <td class="ro">${esc(isoToFr(u.DerniereConnexion))}</td><td class="ro">${esc(u.Commentaire)}</td>
    ${inCell('UTILISATEURS', u.UtilisateurID, 'StatutAcces', 'list', u.StatutAcces, { editable: ed, opts: ['Actif', 'Suspendu', 'Révoqué'] })}
    ${inCell('UTILISATEURS', u.UtilisateurID, 'DebutAcces', 'date', u.DebutAcces, { editable: ed })}
    ${inCell('UTILISATEURS', u.UtilisateurID, 'FinAcces', 'date', u.FinAcces, { editable: ed })}
    ${calcCell(accesEffectif(u) === 'Oui' ? dot('ok', 'Oui') : dot('bad', 'Non'), 'center', `data-calc="acc-${esc(u.UtilisateurID)}"`)}
    ${inCell('UTILISATEURS', u.UtilisateurID, 'CodeHash', 'int', u.CodeHash, { editable: ed, cls: 'center', numeric: false })}</tr>`).join('');
  return sheetBanner('UTILISATEURS') + sheetSub('Comptes, rôles et accès — l\'accès effectif dépend du statut, des dates de validité et de la date de référence.') + legendHtml(ed) +
    wrapMode(ed, `<div class="panel no-pad"><div class="panel-head"><span>Comptes utilisateurs</span><span class="chip grey">${ERP_DB.users.length} comptes</span></div><div class="panel-body">
      <div class="table-wrap"><table class="xl"><thead><tr><th>UtilisateurID</th><th>NomComplet</th><th>Login</th><th>Role</th><th>Actif</th><th>DerniereConnexion</th><th>Commentaire</th><th>StatutAcces</th><th>DebutAcces</th><th>FinAcces</th><th class="calc">AccesEffectif</th><th>CodeHash</th></tr></thead>
      <tbody>${rows}</tbody></table></div></div></div>
    <div class="panel"><div class="panel-head">OUTIL — CALCUL DU CODE D'ACCÈS (CodeHash)</div><div class="panel-body">
      <div class="matricule-box"><div class="lbl">Login</div><div><input class="in" id="hashLogin" value="nouveau.login" autocomplete="off"></div>
      <div class="lbl">Code d'accès choisi</div><div><input class="in" id="hashCode" type="text" value="Code@2026" autocomplete="off"></div>
      <div class="lbl">CodeHash à copier</div><div><span class="calc-field center" id="hashResult" style="font-size:18px">${codeHash('nouveau.login', 'Code@2026')}</span></div></div>
      <p class="foot-note">24 caractères maximum pour « login|code ». Le résultat se saisit dans la colonne CodeHash du compte concerné.</p></div></div>`);
}

/* ---- ADMIN_ACCES ---- */
function viewAdminAcces() {
  const ed = canEdit('ADMIN_ACCES');
  const roles = ERP_DB.roles;
  const rrows = roles.map((r, i) => `<tr><td class="ro center">${i + 1}</td><td class="ro" style="font-weight:700;color:var(--navy)">${esc(r.nom)}</td><td class="ro">${esc(r.perimetre)}</td></tr>`).join('');
  const mrows = SEED.sheets.map(s => `<tr><td class="ro" style="font-weight:700;color:${RUB_COLORS[RUB_OF[s.nom]]}">${esc(s.nom)}</td><td class="ro">${esc(s.intitule)}</td>
    ${roles.map((r, k) => `<td class="cell-in">${ctl('MATRIX', s.nom, k, 'level', (ERP_DB.matrix[s.nom] || [])[k] || 'Aucun', { editable: ed })}</td>`).join('')}</tr>`).join('');
  return sheetBanner('ADMIN_ACCES') + sheetSub(SEED.admin_notes.sous_titre) + legendHtml(ed) +
    `<div class="notice warn"><strong>À LIRE — LIMITES DE CETTE FEUILLE.</strong> ${esc(SEED.admin_notes.limites.replace(/^À LIRE — LIMITES DE CETTE FEUILLE\.\s*/, ''))}</div>` +
    `<div class="panel no-pad"><div class="panel-head">Rôles</div><div class="panel-body"><div class="table-wrap" style="max-height:none"><table class="xl"><thead><tr><th style="width:60px">N°</th><th style="width:240px">Rôle</th><th>Périmètre</th></tr></thead><tbody>${rrows}</tbody></table></div></div></div>` +
    wrapMode(ed, `<div class="panel no-pad"><div class="panel-head"><span>MATRICE DES DROITS PAR FEUILLE — Admin · Saisie · Lecture · Aucun</span><span class="chip grey">${SEED.sheets.length} feuilles × ${roles.length} rôles</span></div><div class="panel-body">
      <div class="table-wrap"><table class="xl"><thead><tr><th>Feuille</th><th>Intitulé</th>${roles.map(r => `<th style="min-width:128px">${esc(r.nom)}</th>`).join('')}</tr></thead><tbody>${mrows}</tbody></table></div></div></div>`);
}

/* ==========================================================================
   SECTION 12 — ÉCRAN ACCUEIL
   ========================================================================== */
let LOGIN_MSG = '';
function kpiValueText(i, v) {
  if (v === '' || v == null || isNaN(v)) return esc(v == null ? '' : v);
  return KPI_FORMATS[i] === 'money' ? fmtNum(Math.round(Number(v)), 0) : fmtNum(v, 0);
}
function statusClass(i, text) {
  const t = String(text).toUpperCase();
  if (i === 0) return /APPROUV/.test(t) ? 'ok' : /BLOQU|REFUS/.test(t) ? 'bad' : 'warn';
  if (i === 1) return /ÉQUILIBR|EQUILIBR/.test(t) && !/DÉSÉQUILIBR|DESEQUILIBR/.test(t) ? 'ok' : 'bad';
  const neg = t.match(/NET N[ÉE]GATIF\s*:\s*(\d+)/), al = t.match(/ALERTES OUVERTES\s*:\s*(\d+)/);
  if (neg && Number(neg[1]) > 0) return 'bad';
  return al && Number(al[1]) > 0 ? 'warn' : 'ok';
}
function viewHome() {
  const A = SEED.accueil;
  const pi = periodInfo();
  const soc = param('Societe') || 'BETON CONSULT TOGO';
  const kpis = liveKpis().map((k, i) => {
    const open = canOpen(KPI_TARGETS[i]);
    const val = open ? kpiValueText(i, k.value) : '🔒';
    return `<div class="kpi" style="border-top-color:${KPI_COLORS[i]};cursor:${open ? 'pointer' : 'not-allowed'}" ${open ? `data-go="${KPI_TARGETS[i]}"` : ''}>
      <div class="k-label">${esc(k.label)}</div><div class="k-value" style="color:${KPI_COLORS[i]}">${val}</div><div class="k-sub">${esc(k.sub)}</div></div>`;
  }).join('');
  const st = ERP_DB.accueil.statut;
  const chips = [st.circuit, st.ecritures, st.alertes].map((t, i) => {
    const c = statusClass(i, t);
    const open = canOpen(STATUS_TARGETS[i]);
    return `<div class="status-chip ${c === 'ok' ? '' : c}" ${open ? `data-go="${STATUS_TARGETS[i]}" style="cursor:pointer"` : ''}>${dot(c, '')}${esc(t)}</div>`;
  }).join('');
  const users = ERP_DB.users;
  const selLogin = (SESSION ? SESSION.login : (document.getElementById('loginSel') && document.getElementById('loginSel').value)) || (users[0] && users[0].Login);
  const stateTxt = SESSION ? `✔  Connecté : ${SESSION.nom}   ·   rôle : ${SESSION.role}` : `✖  ${LOGIN_MSG || 'Non connecté — choisir l\'identifiant et saisir le code d\'accès'}`;
  const session = `<div class="session-band"><span class="session-label">🔐  SESSION</span>
    <label>Login <select class="in" id="loginSel">${users.map(u => `<option value="${esc(u.Login)}"${u.Login === selLogin ? ' selected' : ''}>${esc(u.Login)}</option>`).join('')}</select></label>
    <label>Code d'accès <input class="in" type="password" id="loginCode" autocomplete="off" placeholder="Code d'accès"></label>
    <button class="btn btn-navy" data-act="login" type="button">Connexion</button><button class="btn btn-grey" data-act="logout" type="button">Déconnexion</button>
    <div class="session-state ${SESSION ? '' : 'bad'}" id="sessionState">${esc(stateTxt)}</div></div>
    <div class="session-help">${esc(A.aide_session)}</div>
    <details class="demo-accounts"><summary>Comptes de démonstration (cliquer pour remplir le formulaire)</summary><table><thead><tr><th>Login</th><th>Code d'accès</th><th>Rôle</th><th>Accès</th><th></th></tr></thead><tbody>
      ${users.map(u => `<tr><td>${esc(u.Login)}</td><td>${esc(SEED.pins[u.Login] || '—')}</td><td>${esc(u.Role)}</td><td>${accesEffectif(u) === 'Oui' ? dot('ok', 'actif') : dot('bad', u.StatutAcces)}</td>
      <td><button class="btn btn-ghost btn-small" data-act="fill-login" data-l="${esc(u.Login)}">Remplir</button></td></tr>`).join('')}</tbody></table></details>`;
  const grid = RUB_CODES.map(code => {
    const info = RUB_INFO[code];
    const links = RUB_SHEETS[code].map(n => {
      const meta = SHEET_META[n] || { intitule: '' };
      const lvl = levelOf(n);
      const lock = lvl === 'Aucun';
      return `<button class="sheet-link ${lock ? 'locked' : ''}" style="--c:${RUB_COLORS[code]}" data-go="${n}" type="button">
        ${lock ? `<span>🔒</span><span class="sl-name">${esc(n)}</span><span class="sl-label">— accès non autorisé</span>`
          : `<span>▸</span><span class="sl-name">${esc(n)}</span><span class="sl-label">— ${esc(meta.intitule)}</span><span class="sl-level"><span class="access-badge access-${lvl}">${lvl}</span></span>`}</button>`;
    }).join('');
    return `<div class="rub-block"><div class="rub-head" style="background:${RUB_COLORS[code]}">${code}  •  ${esc(info.titre)}</div><div class="rub-desc">${esc(info.desc)}</div>${links}</div>`;
  }).join('');
  return `<div class="home-title"><h2>${esc(A.titre)}</h2></div>
    <div class="home-sub">${esc(soc)}   |   Bureau d'études &amp; de contrôle — Génie civil   |   Période de paie : ${esc(pi.label)}</div>
    <div class="home-version">${esc(A.version)}</div>
    <div class="kpi-row">${kpis}</div><div class="status-row">${chips}</div>${session}
    <div class="nav-title">${esc(A.aide_nav)}</div><div class="nav-grid">${grid}</div>
    <div class="important-box">${esc(A.important)}</div><div class="foot-note">${esc(A.pied)}</div>`;
}

/* ==========================================================================
   SECTION 13 — AFFICHAGE : EN-TÊTE, NAVIGATION DE FEUILLE, ONGLETS, VUE ACTIVE
   ========================================================================== */
const $ = id => document.getElementById(id);

function renderHeader() {
  const pi = periodInfo();
  const soc = param('Societe') || 'BETON CONSULT TOGO';
  $('hdrTitle').textContent = `ERP RH • PAIE • CONTRATS — ${soc} | Bureau d'études & de contrôle — Génie civil | Période de paie : ${pi.label}`;
  $('hdrSub').textContent = 'Version web autonome du classeur Excel V9 · données fictives de démonstration';
  $('hdrSessionText').textContent = SESSION ? `🔐 Session : ${SESSION.nom} — rôle ${SESSION.role}` : '🔐 Session : non connectée (menu verrouillé)';
  const src = ERP_DB.meta.importedFile ? `import « ${ERP_DB.meta.importedFile} »` : 'démonstration';
  $('hdrStorage').textContent = `Données : ${src} · ${STORAGE_OK ? 'sauvegarde locale active' : 'stockage local saturé'}`;
  document.title = `${CURRENT === 'ACCUEIL' ? 'ACCUEIL' : CURRENT} — ERP RH • PAIE • CONTRATS`;
}

function renderNav() {
  const nav = $('sheetNav');
  if (CURRENT === 'ACCUEIL') { nav.classList.add('hidden'); nav.innerHTML = ''; return; }
  const i = SHEET_ORDER.indexOf(CURRENT);
  const prev = SHEET_ORDER[(i - 1 + SHEET_ORDER.length) % SHEET_ORDER.length];
  const next = SHEET_ORDER[(i + 1) % SHEET_ORDER.length];
  const lvl = levelOf(CURRENT);
  const r = RUB_OF[CURRENT];
  nav.classList.remove('hidden');
  nav.innerHTML = `<button class="nav-btn" style="background:${RUB_COLORS[r]}" data-go="ACCUEIL">↩ Accueil</button>
    <button class="nav-btn secondary" data-go="${prev}" title="${esc(prev)}">◀ Précédent</button>
    <button class="nav-btn secondary" data-go="${next}" title="${esc(next)}">Suivant ▶</button>
    <span class="sheet-badge">Feuille ${i} / ${SHEET_ORDER.length - 1} · ${esc(CURRENT)} · Droit d'accès :
      <span class="access-badge access-${lvl}" id="accessBadge">${lvl}</span></span>`;
}

function renderTabs() {
  $('tabStrip').innerHTML = SHEET_ORDER.map(n => {
    const open = canOpen(n);
    return `<button class="tab ${n === CURRENT ? 'active' : ''} ${open ? '' : 'locked'}" style="--c:${RUB_COLORS[RUB_OF[n]]}" data-go="${n}" title="${esc(n)}${open ? '' : ' — accès non autorisé'}">${open ? '' : '🔒 '}${esc(n)}</button>`;
  }).join('');
  const act = $('tabStrip').querySelector('.tab.active');
  if (act && act.scrollIntoView) act.scrollIntoView({ block: 'nearest', inline: 'center' });
}

function lockedHtml(name) {
  return sheetBanner(name) + `<div class="notice bad"><strong>🔒 Accès non autorisé.</strong> ${SESSION
    ? `Le rôle « ${esc(SESSION.role)} » n'a aucun droit sur la feuille ${esc(name)} (matrice ADMIN_ACCES).`
    : 'Aucune session ouverte : connectez-vous depuis l\'ACCUEIL pour déverrouiller le menu.'}</div>
    <button class="btn btn-teal" data-go="ACCUEIL">↩ Retour à l'accueil</button>`;
}

function sheetHtml(name) {
  if (name === 'ACCUEIL') return viewHome();
  if (!canOpen(name)) return lockedHtml(name);
  if (TABLE_NAMES.includes(name)) return viewTable(name);
  switch (name) {
    case 'PARAMETRES': return viewParametres();
    case 'RUBRIQUES_PAIE': return viewRubriques();
    case 'BAREMES': return viewBaremes();
    case 'ASSIETTES': return viewAssiettes();
    case 'PARAMETRES_CONVENTION': return viewConvention();
    case 'BAREME_IRPP': return viewIrpp();
    case 'REGIMES_PERSONNEL': return viewRegimes();
    case 'LISTES_REFERENCE': return viewListes();
    case 'AUDIT_LOG': return viewAudit();
    case 'UTILISATEURS': return viewUtilisateurs();
    case 'ADMIN_ACCES': return viewAdminAcces();
    case 'PERIODE_PAIE':
      return sheetBanner(name) + sheetSub('Période de paie — ouvrir, clôturer et archiver un mois.') + legendHtml(canEdit(name)) + periodPanel() +
        (ERP_DB.raw[name] ? genericBody(name) : '<div class="notice info">Calendrier des 12 mois, clôture en 6 étapes et archivage : modules activés à l\'étape suivante (ou importez le classeur Excel V9 pour voir la feuille).</div>');
    default:
      return sheetBanner(name) + sheetSub((SHEET_META[name] || {}).intitule || '') + genericBody(name);
  }
}

/* Graphiques Chart.js (barèmes) */
function trLabel(min, max) { return `${fmtNum(min)} – ${max === '' || max == null ? 'et plus' : fmtNum(max)}`; }
function mkBar(canvasId, labels, data, color, title) {
  const cv = $(canvasId);
  if (!cv) return;
  if (typeof Chart === 'undefined') { cv.parentNode.innerHTML = '<div class="notice warn">Chart.js est indisponible (connexion Internet requise pour charger la librairie).</div>'; return; }
  CHARTS.push(new Chart(cv.getContext('2d'), {
    type: 'bar',
    data: { labels, datasets: [{ label: title, data, backgroundColor: color, borderRadius: 3 }] },
    options: {
      responsive: true, maintainAspectRatio: false,
      plugins: { legend: { display: false }, tooltip: { callbacks: { label: c => ' ' + c.parsed.y.toLocaleString('fr-FR') + ' %' } } },
      scales: { y: { beginAtZero: true, title: { display: true, text: 'Taux (%)' }, ticks: { callback: v => v + ' %' } }, x: { title: { display: true, text: 'Tranche (FCFA)' } } }
    }
  }));
}
function drawCharts() {
  CHARTS.forEach(c => { try { c.destroy(); } catch (e) { /* ignore */ } });
  CHARTS = [];
  if (CURRENT === 'BAREMES' && canOpen('BAREMES')) {
    const L = ERP_DB.BAREMES;
    mkBar('chartBareme', L.map(r => trLabel(r.TrancheMin, r.TrancheMax)), L.map(r => Math.round(Number(r.Taux || 0) * 10000) / 100), '#5B6B7F', 'Taux appliqué par tranche');
  }
  if (CURRENT === 'BAREME_IRPP' && canOpen('BAREME_IRPP')) {
    const L = ERP_DB.BAREME_IRPP;
    mkBar('chartIrpp', L.map(r => trLabel(r.Min, r.Max)), L.map(r => Math.round(Number(r.Taux || 0) * 10000) / 100), '#17365D', 'Taux marginal');
  }
}

function renderView() {
  $('view').innerHTML = sheetHtml(CURRENT);
  drawCharts();
}
function render() {
  renderHeader(); renderNav(); renderTabs(); renderView();
}

/* Mise à jour des cellules calculées sans reconstruire la feuille (le focus reste en place) */
const SOCIAL_PARAMS = { CnssSal: 'CNSS Salarie', CnssEmp: 'CNSS Employeur', AmuSal: 'AMU Salarie', AmuEmp: 'AMU Employeur' };
function calcHtml(k) {
  let m;
  if (k.startsWith('param-')) { const n = k.slice(6); const v = calcParam(n); return esc(n === 'DateReference' ? isoToFr(v) : v); }
  if (k === 'pi-label') return esc(periodInfo().label);
  if (k === 'pi-id') return esc(periodInfo().paieId);
  if ((m = /^social-(\w+)$/.exec(k))) return esc(fmtPct(param(SOCIAL_PARAMS[m[1]])));
  if (k === 'gen-num' || k === 'gen-mat') { const g = ERP_DB.GENERATEUR; const x = nextMatricule(g.population, g.dateEntree); return k === 'gen-num' ? String(x.next) : esc(x.matricule); }
  if ((m = /^coh-bar-(\d+)$/.exec(k))) return baremeCoherence(ERP_DB.BAREMES, +m[1], 'TrancheMin', 'TrancheMax');
  if ((m = /^coh-irpp-(\d+)$/.exec(k))) return baremeCoherence(ERP_DB.BAREME_IRPP, +m[1], 'Min', 'Max');
  if ((m = /^ass-(\d+)$/.exec(k))) { const r = ERP_DB.ASSIETTES[+m[1]]; return r && ERP_DB.RUBRIQUES_PAIE.some(x => String(x.Code) === String(r.RubriqueCode)) ? dot('ok', 'Rubrique connue') : dot('warn', 'Code absent de RUBRIQUES_PAIE'); }
  if ((m = /^acc-(.+)$/.exec(k))) { const u = ERP_DB.users.find(x => x.UtilisateurID === m[1]); return u && accesEffectif(u) === 'Oui' ? dot('ok', 'Oui') : dot('bad', 'Non'); }
  return null;
}
function refreshCalc() {
  document.querySelectorAll('[data-calc]').forEach(el => { const h = calcHtml(el.dataset.calc); if (h !== null) el.innerHTML = h; });
}

/* ==========================================================================
   SECTION 14 — NAVIGATION
   ========================================================================== */
function goTo(sheet, fromHash) {
  if (!SHEET_ORDER.includes(sheet)) return;
  if (!canOpen(sheet)) {
    toast(SESSION ? `🔒 Accès non autorisé à ${sheet} pour le rôle « ${SESSION.role} ».` : `🔒 ${sheet} : connectez-vous d'abord depuis l'ACCUEIL.`, 'warn');
    if (fromHash) { CURRENT = 'ACCUEIL'; render(); }
    return;
  }
  if (!fromHash && location.hash !== '#' + sheet) { location.hash = '#' + sheet; return; }   // hashchange → routeFromHash → rendu
  CURRENT = sheet;
  render();
  window.scrollTo(0, 0);
}
function routeFromHash() {
  const h = decodeURIComponent((location.hash || '').replace(/^#\/?/, ''));
  if (SHEET_ORDER.includes(h)) goTo(h, true); else { CURRENT = 'ACCUEIL'; render(); }
}

/* ==========================================================================
   SECTION 15 — SESSION (connexion / déconnexion)
   ========================================================================== */
function doLogin() {
  const login = $('loginSel').value;
  const code = $('loginCode').value;
  const res = tryLogin(login, code);
  if (res.ok) {
    res.user.DerniereConnexion = nowStamp();
    setSession(res.user);
    LOGIN_MSG = '';
    audit('Connexion', 'ACCUEIL', login, '', 'Succès', 'Ouverture de session');
    saveDB();
    toast(`Bienvenue ${res.user.NomComplet} — rôle ${res.user.Role}`, 'ok');
  } else {
    LOGIN_MSG = res.msg;
    ERP_DB.audit.push({ Horodatage: nowStamp(), Utilisateur: login, Action: 'Connexion refusée', Module: 'ACCUEIL', Identifiant: login, AncienneValeur: '', NouvelleValeur: '', Commentaire: res.msg });
    saveDB();
    toast(res.msg, 'bad');
  }
  render();
}
function doLogout() {
  if (SESSION) { audit('Déconnexion', 'ACCUEIL', SESSION.login, '', '', 'Fermeture de session'); saveDB(); }
  clearSession();
  LOGIN_MSG = 'Déconnecté — menu verrouillé';
  CURRENT = 'ACCUEIL';
  if (location.hash !== '#ACCUEIL') location.hash = '#ACCUEIL';
  render();
}

/* ==========================================================================
   SECTION 16 — ÉDITION : LIGNES AJOUTÉES / SUPPRIMÉES, LISTES
   ========================================================================== */
async function addRow(sheet) {
  if (!canEdit(sheet)) return toast('Droit insuffisant (lecture seule).', 'bad');
  let obj, id;
  if (sheet === 'RUBRIQUES_PAIE') {
    const max = ERP_DB.RUBRIQUES_PAIE.reduce((m, r) => Math.max(m, parseInt(r.Code, 10) || 0), 0);
    obj = { Code: String(Math.min(9999, max + 100)), Libelle: 'Nouvelle rubrique', Nature: 'Gain' }; id = obj.Code;
    if (ERP_DB.RUBRIQUES_PAIE.some(r => r.Code === obj.Code)) obj.Code = String(max + 1);
  } else if (sheet === 'BAREMES') {
    const last = ERP_DB.BAREMES[ERP_DB.BAREMES.length - 1];
    obj = { TrancheMin: last && last.TrancheMax !== '' ? Number(last.TrancheMax) + 1 : 0, TrancheMax: '', Taux: 0, Deduction: 0, Commentaire: '', Actif: 'Oui' }; id = 'tranche ' + (ERP_DB.BAREMES.length + 1);
  } else if (sheet === 'ASSIETTES') {
    obj = { RubriqueCode: '', LibelleAssiette: '', SoumisCNSS: 'Oui', SoumisIRPP: 'Oui', SoumisChargesPatronales: 'Oui', Commentaire: '' }; id = 'nouvelle assiette';
  } else return;
  ERP_DB[sheet].push(obj);
  audit('Ajout de ligne', sheet, id, '', JSON.stringify(obj), '');
  saveDB(); renderView(); toast('Ligne ajoutée — complétez les champs jaunes.', 'ok');
}
async function delRow(sheet, i) {
  if (!canEdit(sheet)) return toast('Droit insuffisant (lecture seule).', 'bad');
  const list = ERP_DB[sheet];
  const row = list[i];
  if (!row) return;
  if (sheet === 'RUBRIQUES_PAIE' && ERP_DB.ASSIETTES.some(a => String(a.RubriqueCode) === String(row.Code)))
    toast(`La rubrique ${row.Code} est référencée dans ASSIETTES : pensez à mettre cette feuille à jour.`, 'warn', 6000);
  const ok = await confirmModal('Supprimer la ligne', `Supprimer définitivement cette ligne de <strong>${esc(sheet)}</strong> ?<br><small>${esc(Object.values(row).slice(0, 3).join(' · '))}</small>`, 'Supprimer', 'btn-red');
  if (!ok) return;
  list.splice(i, 1);
  audit('Suppression de ligne', sheet, Object.values(row)[0], JSON.stringify(row), '', '');
  saveDB(); renderView(); toast('Ligne supprimée.', 'ok');
}
function addListValue(name) {
  if (!canEdit('LISTES_REFERENCE')) return toast('Droit insuffisant (lecture seule).', 'bad');
  const inp = document.querySelector(`[data-newlist="${CSS.escape(name)}"]`);
  const v = inp ? inp.value.trim() : '';
  if (!v) return toast('Saisir une valeur avant d\'ajouter.', 'warn');
  if (ERP_DB.LISTES_REFERENCE[name].some(x => x.toLowerCase() === v.toLowerCase())) return toast('Cette valeur existe déjà dans la liste.', 'warn');
  ERP_DB.LISTES_REFERENCE[name].push(v);
  audit('Ajout de valeur', 'LISTES_REFERENCE', name, '', v, '');
  saveDB(); renderView(); toast(`« ${v} » ajoutée à ${name}.`, 'ok');
  const again = document.querySelector(`[data-newlist="${CSS.escape(name)}"]`); if (again) again.focus();
}
async function delListValue(name, i) {
  if (!canEdit('LISTES_REFERENCE')) return toast('Droit insuffisant (lecture seule).', 'bad');
  const v = ERP_DB.LISTES_REFERENCE[name][i];
  const ok = await confirmModal('Supprimer la valeur', `Retirer « <strong>${esc(v)}</strong> » de la liste ${esc(name)} ?`, 'Supprimer', 'btn-red');
  if (!ok) return;
  ERP_DB.LISTES_REFERENCE[name].splice(i, 1);
  audit('Suppression de valeur', 'LISTES_REFERENCE', name, v, '', '');
  saveDB(); renderView();
}

/* Réaction à la modification d'un champ (événement change) */
function onFieldChange(el) {
  const { s, i, f, k } = el.dataset;
  const meta = el.dataset.m ? JSON.parse(el.dataset.m) : {};
  const res = applyEdit(s, i, f, k, el.value, meta);
  const t = editTarget(s, i, f);
  if (!res.ok) {
    el.classList.add('invalid');
    toast(res.msg, 'bad');
    if (t.obj) el.value = k === 'date' || k === 'yn' || k === 'list' || k === 'level' ? (t.obj[t.field] == null ? '' : t.obj[t.field]) : shown(k, t.obj[t.field], meta);
    setTimeout(() => el.classList.remove('invalid'), 1600);
    return;
  }
  el.classList.remove('invalid');
  if (k !== 'date' && k !== 'yn' && k !== 'list' && k !== 'level') el.value = shown(k, res.value, meta);
  if (res.same) return;
  if (s === 'MATRIX') {
    el.className = el.className.replace(/lv-\w+/, 'lv-' + res.value);
    renderTabs(); renderNav();
    return;
  }
  if (s === 'UTILISATEURS' && revalidateSession()) { CURRENT = 'ACCUEIL'; render(); return; }
  if (s === 'PERIODE' || (s === 'RUBRIQUES_PAIE' && f === 'Nature') || (s === 'PARAMETRES_CONVENTION' && f === 'Statut') || s === 'UTILISATEURS') { render(); return; }
  renderHeader(); refreshCalc(); drawCharts();
}

/* ==========================================================================
   SECTION 17 — IMPORT EXCEL (SheetJS) ET SAUVEGARDE JSON
   ========================================================================== */
/* Convertit une cellule SheetJS en valeur simple (dates → texte ISO, erreurs → vide) */
function cellVal(c) {
  if (!c || c.v === undefined || c.v === null) return '';
  if (c.t === 'e') return '';
  const x = c.v;
  if (x instanceof Date) {
    const d = new Date(x.getTime() + 30000);
    const day = isoDate(d);
    return (d.getHours() || d.getMinutes()) ? `${day} ${pad(d.getHours())}:${pad(d.getMinutes())}` : day;
  }
  if (typeof x === 'string') return x.trim() === '' ? '' : x;
  return x;
}
function sheetToAOA(ws) {
  if (!ws || !ws['!ref']) return [];
  const rg = XLSX.utils.decode_range(ws['!ref']);
  const out = [];
  for (let r = rg.s.r; r <= rg.e.r; r++) {
    const row = [];
    for (let c = rg.s.c; c <= rg.e.c; c++) row.push(cellVal(ws[XLSX.utils.encode_cell({ r, c })]));
    out.push(row);
  }
  return out;
}
const isEmptyRow = r => r.every(x => x === '' || x == null);
function findRow(aoa, pred, max = 60) {
  for (let r = 0; r < Math.min(max, aoa.length); r++) if (pred(aoa[r])) return r;
  return -1;
}
/* Lit un tableau : en-tête repéré par pred ; lignes jusqu'à la première cellule de gauche vide */
function readTable(aoa, pred, ncols) {
  const h = findRow(aoa, pred);
  if (h < 0) return null;
  const rows = [];
  for (let r = h + 1; r < aoa.length; r++) {
    if (aoa[r][0] === '' || aoa[r][0] == null) break;
    rows.push(aoa[r].slice(0, ncols));
  }
  return { header: aoa[h].slice(0, ncols), rows, at: h };
}
const S = x => (x == null ? '' : x);
const NUM = x => (typeof x === 'number' ? x : (x === '' ? '' : (isNaN(parseNum(x)) ? x : parseNum(x))));

function trimAoa(aoa, maxRows, maxCols) {
  let rows = aoa.slice(0, maxRows).map(r => r.slice(0, maxCols));
  while (rows.length && isEmptyRow(rows[rows.length - 1])) rows.pop();
  let w = 0; rows.forEach(r => { for (let i = r.length - 1; i >= 0; i--) if (r[i] !== '' && r[i] != null) { w = Math.max(w, i + 1); break; } });
  return rows.map(r => r.slice(0, w));
}
function parseGeneric(name, aoa) {
  const stamp = isoDate(new Date());
  if (FREE_LAYOUT.includes(name)) return { layout: 'free', headers: [], rows: trimAoa(aoa, 80, 24), importedAt: stamp };
  let h = -1;
  for (let r = 0; r < Math.min(10, aoa.length); r++) {
    const strs = aoa[r].filter(x => typeof x === 'string' && x !== '' && !NAV_LABELS.includes(x));
    if (strs.length >= 3) { h = r; break; }
  }
  if (h < 0) return { layout: 'free', headers: [], rows: trimAoa(aoa, 80, 24), importedAt: stamp };
  let hdr = aoa[h].map(x => (x == null ? '' : String(x)));
  let n = hdr.findIndex(x => NAV_LABELS.includes(x));
  if (n < 0) n = hdr.length;
  while (n > 0 && !hdr[n - 1]) n--;
  hdr = hdr.slice(0, n).map((x, i) => x || 'Col ' + (i + 1));
  const rows = aoa.slice(h + 1, h + 1 + 3000).map(r => r.slice(0, n));
  while (rows.length && isEmptyRow(rows[rows.length - 1])) rows.pop();
  return { layout: 'table', headers: hdr, rows, importedAt: stamp };
}

/* --- analyseurs des feuilles du module 01 et des feuilles de pilotage --- */
const PARSERS = {
  PARAMETRES(aoa, db) {
    const t = readTable(aoa, r => r[0] === 'Paramètre' && r[1] === 'Valeur', 3);
    if (!t || !t.rows.length) return false;
    db.PARAMETRES = t.rows.map(r => ({ Parametre: String(r[0]), Valeur: S(r[1]), Commentaire: S(r[2]) }));
    return true;
  },
  PERIODE_PAIE(aoa, db) {
    const val = label => { const r = aoa.find(x => String(x[1]).trim() === label); return r ? r[4] : undefined; };
    const mode = val("Mode d'activation du mois"), mois = val('Mois manuel (1 à 12)'), an = val('Année manuelle');
    if (mode === undefined && mois === undefined) return false;
    if (mode) db.periode.mode = String(mode);
    if (typeof mois === 'number') db.periode.mois = mois;
    if (typeof an === 'number') db.periode.annee = an;
    return true;
  },
  RUBRIQUES_PAIE(aoa, db) {
    const t = readTable(aoa, r => r[0] === 'Code' && r[1] === 'Libelle', 3);
    if (!t) return false;
    db.RUBRIQUES_PAIE = t.rows.map(r => ({ Code: String(r[0]), Libelle: S(r[1]), Nature: S(r[2]) }));
    return true;
  },
  BAREMES(aoa, db) {
    const t = readTable(aoa, r => r[0] === 'TrancheMin', 6);
    if (!t) return false;
    db.BAREMES = t.rows.map(r => ({ TrancheMin: NUM(r[0]), TrancheMax: NUM(r[1]), Taux: NUM(r[2]), Deduction: NUM(r[3]), Commentaire: S(r[4]), Actif: S(r[5]) || 'Oui' }));
    return true;
  },
  ASSIETTES(aoa, db) {
    const t = readTable(aoa, r => r[0] === 'RubriqueCode', 6);
    if (!t) return false;
    db.ASSIETTES = t.rows.map(r => ({ RubriqueCode: String(r[0]), LibelleAssiette: S(r[1]), SoumisCNSS: S(r[2]), SoumisIRPP: S(r[3]), SoumisChargesPatronales: S(r[4]), Commentaire: S(r[5]) }));
    return true;
  },
  PARAMETRES_CONVENTION(aoa, db) {
    const t = readTable(aoa, r => r[0] === 'Paramètre conventionnel', 5);
    if (!t) return false;
    db.PARAMETRES_CONVENTION = t.rows.map(r => ({ Parametre: S(r[0]), Valeur: S(r[1]), Unite: S(r[2]), Statut: S(r[3]), Reference: S(r[4]) }));
    const w = aoa.find(r => r[0] === 'AVERTISSEMENT');
    if (w && w[1]) db.CONVENTION_AVERTISSEMENT = String(w[1]);
    return true;
  },
  BAREME_IRPP(aoa, db) {
    const t = readTable(aoa, r => String(r[0]).startsWith('Tranche annuelle'), 5);
    if (!t) return false;
    db.BAREME_IRPP = t.rows.map(r => ({ Min: NUM(r[0]), Max: NUM(r[1]), Taux: NUM(r[2]), Statut: S(r[3]), Note: S(r[4]) }));
    const w = aoa.find(r => r[0] === 'IMPORTANT');
    if (w && w[1]) db.IRPP_NOTE = String(w[1]);
    return true;
  },
  REGIMES_PERSONNEL(aoa, db) {
    const t = readTable(aoa, r => r[0] === 'Code' && r[1] === 'Type de travailleur', 15);
    if (!t) return false;
    db.REGIMES = t.rows.map(r => { const o = {}; REGIME_KEYS.forEach((k, i) => { o[k] = (k === 'Retenue' || k === 'DureeMax') ? NUM(r[i]) : S(r[i]); }); return o; });
    const s = readTable(aoa, r => r[0] === 'Régime social', 6);
    if (s) db.REGIMES_SOCIAUX = s.rows.map(r => ({ Regime: S(r[0]), CnssSal: NUM(r[1]), CnssEmp: NUM(r[2]), AmuSal: NUM(r[3]), AmuEmp: NUM(r[4]), Statut: S(r[5]) }));
    const gp = aoa.find(r => r[0] === 'Population'), gd = aoa.find(r => r[0] === "Date d'entrée");
    if (gp && gp[2]) db.GENERATEUR.population = String(gp[2]);
    if (gd && gd[2]) db.GENERATEUR.dateEntree = String(gd[2]).slice(0, 10);
    return true;
  },
  LISTES_REFERENCE(aoa, db) {
    const h = findRow(aoa, r => r[0] === 'Nationalités');
    if (h < 0) return false;
    const out = {};
    aoa[h].forEach((name, c) => {
      if (!name) return;
      const vals = [];
      for (let r = h + 1; r < aoa.length && vals.length < 500; r++) { const v = aoa[r][c]; if (v !== '' && v != null) vals.push(String(v)); }
      out[String(name)] = vals;
    });
    db.LISTES_REFERENCE = out;
    return true;
  },
  UTILISATEURS(aoa, db) {
    const t = readTable(aoa, r => r[0] === 'UtilisateurID', 12);
    if (!t) return false;
    const keys = ['UtilisateurID', 'NomComplet', 'Login', 'Role', 'Actif', 'DerniereConnexion', 'Commentaire', 'StatutAcces', 'DebutAcces', 'FinAcces', 'AccesEffectif', 'CodeHash'];
    db.users = t.rows.filter(r => r[2]).map(r => { const o = {}; keys.forEach((k, i) => { o[k] = r[i] === undefined ? '' : r[i]; }); return o; });
    return true;
  },
  ADMIN_ACCES(aoa, db) {
    const rh = findRow(aoa, r => r[0] === 'N°' && r[1] === 'Rôle');
    const mh = findRow(aoa, r => r[0] === 'Feuille' && r[1] === 'Intitulé');
    if (rh < 0 || mh < 0) return false;
    const roles = [];
    for (let r = rh + 1; r < aoa.length && aoa[r][1]; r++) roles.push({ nom: String(aoa[r][1]), perimetre: S(aoa[r][2]) });
    const names = [];                                                   // rôles = colonnes contiguës D, E, F… (une colonne cachée à droite est ignorée)
    for (let c = 3; c < aoa[mh].length && aoa[mh][c] !== '' && aoa[mh][c] != null; c++) names.push(String(aoa[mh][c]));
    const matrix = {};
    for (let r = mh + 1; r < aoa.length && aoa[r][0]; r++) matrix[String(aoa[r][0])] = names.map((_, k) => S(aoa[r][3 + k]) || 'Aucun');
    if (!roles.length || !Object.keys(matrix).length) return false;
    db.roles = names.map(n => roles.find(x => x.nom === n) || { nom: n, perimetre: '' });
    db.matrix = matrix;
    return true;
  },
  AUDIT_LOG(aoa, db) {
    const t = readTable(aoa, r => r[0] === 'Horodatage', 8);
    if (!t) return false;
    db.audit = t.rows.map(r => { const o = {}; SEED.AUDIT_COLS.forEach((k, i) => { o[k] = S(r[i]); }); return o; });
    return true;
  },
  ACCUEIL(aoa, db) {
    const h = findRow(aoa, r => r.includes('EFFECTIF ACTIF'));
    if (h < 0) return false;
    const cols = [1, 3, 5, 7, 9, 11];
    const kpi = cols.map(c => ({ label: S(aoa[h][c]), value: S(aoa[h + 1] && aoa[h + 1][c]), sub: S(aoa[h + 2] && aoa[h + 2][c]) }));
    if (kpi.every(k => k.label)) db.accueil.kpi = kpi;
    const flat = [].concat(...aoa).filter(x => typeof x === 'string');
    const pick = p => flat.find(x => x.startsWith(p));
    const c = pick('Circuit de validation'), e = pick('Écritures comptables'), a = pick('Alertes ouvertes');
    if (c) db.accueil.statut.circuit = c;
    if (e) db.accueil.statut.ecritures = e;
    if (a) db.accueil.statut.alertes = a;
    return true;
  }
};

function parseWorkbook(wb) {
  const db = ERP_DB;
  const report = { ok: [], generic: [], failed: [], other: [] };
  const found = {};
  wb.SheetNames.forEach(n => {
    const key = SHEET_ORDER.find(s => s.toLowerCase() === n.trim().toLowerCase());
    if (key) found[key] = sheetToAOA(wb.Sheets[n]); else report.other.push(n);
  });
  // les feuilles de paramétrage et de pilotage ont un analyseur dédié
  ['PARAMETRES', 'PERIODE_PAIE', 'RUBRIQUES_PAIE', 'BAREMES', 'ASSIETTES', 'PARAMETRES_CONVENTION', 'BAREME_IRPP', 'REGIMES_PERSONNEL', 'LISTES_REFERENCE', 'UTILISATEURS', 'ADMIN_ACCES', 'AUDIT_LOG', 'ACCUEIL']
    .forEach(n => {
      if (!found[n]) return;
      let okp = false;
      try { okp = PARSERS[n](found[n], db); } catch (e) { okp = false; }
      (okp ? report.ok : report.failed).push(n);
    });
  // modules 02 et 03 : lecture par nom de colonne ; les champs calculés sont recalculés immédiatement
  TABLE_NAMES.forEach(n => {
    if (!found[n]) return;
    let okp = false;
    try { okp = parseTableSheet(found[n], n, db); } catch (e) { okp = false; }
    (okp ? report.ok : report.failed).push(n);
    if (okp) delete db.raw[n];
  });
  ensureIds(db);
  // toutes les feuilles du classeur : copie générique (tableau ou aperçu), sauf pages d'accueil et paramétrage typé
  const typed = ['ACCUEIL', 'PARAMETRES', 'RUBRIQUES_PAIE', 'BAREMES', 'ASSIETTES', 'PARAMETRES_CONVENTION', 'BAREME_IRPP', 'REGIMES_PERSONNEL', 'LISTES_REFERENCE', 'UTILISATEURS', 'ADMIN_ACCES', 'AUDIT_LOG'].concat(TABLE_NAMES);
  Object.keys(found).forEach(n => {
    if (typed.includes(n)) return;
    db.raw[n] = parseGeneric(n, found[n]);
    report.generic.push(n);
  });
  return report;
}

async function importFile(file) {
  if (!file) return;
  const snapshot = JSON.stringify(ERP_DB);
  try {
    if (/\.json$/i.test(file.name)) {
      const db = JSON.parse(await file.text());
      if (!db || !db.PARAMETRES || !db.users) throw new Error('ce fichier JSON n\'est pas une sauvegarde de l\'ERP.');
      ERP_DB = normalizeDB(db);
      ERP_DB.meta.importedFile = file.name;
      audit('Import JSON', 'ACCUEIL', file.name, '', 'Sauvegarde restaurée', 'Restauration d\'une sauvegarde');
      saveDB();
      revalidateSession();
      PAGES = {}; TV = {};
      render();
      toast('Sauvegarde JSON restaurée.', 'ok');
      return;
    }
    if (typeof XLSX === 'undefined') throw new Error('SheetJS est indisponible (connexion Internet requise pour charger la librairie).');
    const wb = XLSX.read(await file.arrayBuffer(), { type: 'array', cellDates: true });
    const rep = parseWorkbook(wb);
    const n = rep.ok.length + rep.generic.length;
    if (!n) throw new Error('aucune feuille reconnue (les noms d\'onglets du classeur V9 sont attendus).');
    ERP_DB.meta.importedFile = file.name;
    ERP_DB.meta.importedAt = nowStamp();
    ERP_DB.meta.source = 'IMPORT EXCEL';
    audit('Import Excel', 'ACCUEIL', file.name, '', `${n} feuille(s)`, `Paramétrage/pilotage : ${rep.ok.join(', ') || '—'} | Données : ${rep.generic.join(', ') || '—'}`);
    const closed = revalidateSession();
    saveDB();
    PAGES = {}; TV = {};
    if (closed) CURRENT = 'ACCUEIL';
    render();
    toast(`Import réussi : ${n} feuille(s) lues` + (rep.failed.length ? ` — structure non reconnue : ${rep.failed.join(', ')}` : '') + (rep.other.length ? ` — ignorées : ${rep.other.length}` : '') + '.', rep.failed.length ? 'warn' : 'ok', 7000);
  } catch (e) {
    ERP_DB = JSON.parse(snapshot);
    toast('Import impossible : ' + e.message, 'bad', 8000);
  }
}

/* ==========================================================================
   SECTION 18 — EXPORTS (JSON et Excel) ET RÉINITIALISATION
   ========================================================================== */
function exportJson() {
  audit('Export JSON', 'ACCUEIL', '', '', 'Sauvegarde .json', 'Téléchargement de la sauvegarde');
  saveDB();
  downloadBlob(new Blob([JSON.stringify(ERP_DB, null, 1)], { type: 'application/json' }), `BETON_CONSULT_TOGO_ERP_sauvegarde_${fileStamp()}.json`);
  toast('Sauvegarde JSON téléchargée.', 'ok');
}

const spread = arr => { const o = ['']; arr.forEach(x => { o.push(x, ''); }); return o; };      // place les valeurs en colonnes B, D, F… (mise en page de l'ACCUEIL)
function buildExportAOA() {
  const db = ERP_DB;
  const pi = periodInfo();
  const T = SEED.REGIMES_TEXTES;
  const A = {};
  A.ACCUEIL = [[SEED.accueil.titre], [`${param('Societe')}   |   Bureau d'études & de contrôle — Génie civil   |   Période de paie : ${pi.label}`], [],
    [], [], spread(db.accueil.kpi.map(k => k.label)), spread(db.accueil.kpi.map(k => k.value)), spread(db.accueil.kpi.map(k => k.sub)), [],
    ['', db.accueil.statut.circuit, '', '', '', db.accueil.statut.ecritures, '', '', '', db.accueil.statut.alertes]];
  A.PARAMETRES = [['Paramètre', 'Valeur', 'Commentaire']].concat(db.PARAMETRES.map(p => [p.Parametre, (PARAM_META[p.Parametre] || {}).kind === 'calc' ? calcParam(p.Parametre) : p.Valeur, p.Commentaire]));
  A.RUBRIQUES_PAIE = [['Code', 'Libelle', 'Nature']].concat(db.RUBRIQUES_PAIE.map(r => [r.Code, r.Libelle, r.Nature]));
  A.BAREMES = [[], ['TrancheMin', 'TrancheMax', 'Taux', 'Deduction', 'Commentaire', 'Actif']].concat(db.BAREMES.map(r => [r.TrancheMin, r.TrancheMax, r.Taux, r.Deduction, r.Commentaire, r.Actif]));
  A.ASSIETTES = [[], ['RubriqueCode', 'LibelleAssiette', 'SoumisCNSS', 'SoumisIRPP', 'SoumisChargesPatronales', 'Commentaire']]
    .concat(db.ASSIETTES.map(r => [r.RubriqueCode, r.LibelleAssiette, r.SoumisCNSS, r.SoumisIRPP, r.SoumisChargesPatronales, r.Commentaire]));
  A.PARAMETRES_CONVENTION = [['Paramètre conventionnel', 'Valeur étudiée', 'Unité / règle', 'Statut validation', 'Référence / commentaire']]
    .concat(db.PARAMETRES_CONVENTION.map(r => [r.Parametre, r.Valeur, r.Unite, r.Statut, r.Reference]), [[], [], ['AVERTISSEMENT', db.CONVENTION_AVERTISSEMENT]]);
  A.BAREME_IRPP = [['Tranche annuelle - minimum', 'Tranche annuelle - maximum', 'Taux étudié', 'Statut', 'Note']]
    .concat(db.BAREME_IRPP.map(r => [r.Min, r.Max, r.Taux, r.Statut, r.Note]), [[], [], ['IMPORTANT', db.IRPP_NOTE]]);
  const g = db.GENERATEUR, gen = nextMatricule(g.population, g.dateEntree);
  A.REGIMES_PERSONNEL = [[T.titre], [T.aide], [], [], SEED.REGIMES_COLS].concat(db.REGIMES.map(r => REGIME_KEYS.map(k => r[k])),
    [[], [T.sociaux], [], ['Régime social', 'CNSS salarié', 'CNSS employeur', 'AMU salarié', 'AMU employeur', 'Statut / commentaire']],
    db.REGIMES_SOCIAUX.map((r, i) => i === 0 ? [r.Regime, param('CNSS Salarie'), param('CNSS Employeur'), param('AMU Salarie'), param('AMU Employeur'), r.Statut] : [r.Regime, r.CnssSal, r.CnssEmp, r.AmuSal, r.AmuEmp, r.Statut]),
    [[], [], [T.mat_titre], [T.mat_1], [T.mat_2], [T.mat_3], [T.mat_4], [], [T.gen_titre], ['Population', '', g.population], ["Date d'entrée", '', g.dateEntree], ['Prochain n°', '', gen.next], ['Matricule proposé', '', gen.matricule]]);
  const names = Object.keys(db.LISTES_REFERENCE);
  const maxLen = Math.max(0, ...names.map(n => db.LISTES_REFERENCE[n].length));
  A.LISTES_REFERENCE = [[SEED.LISTES_TEXTE.titre], [SEED.LISTES_TEXTE.aide], [], names];
  for (let i = 0; i < maxLen; i++) A.LISTES_REFERENCE.push(names.map(n => db.LISTES_REFERENCE[n][i] || ''));
  A.UTILISATEURS = [['UtilisateurID', 'NomComplet', 'Login', 'Role', 'Actif', 'DerniereConnexion', 'Commentaire', 'StatutAcces', 'DebutAcces', 'FinAcces', 'AccesEffectif', 'CodeHash']]
    .concat(db.users.map(u => [u.UtilisateurID, u.NomComplet, u.Login, u.Role, u.Actif, u.DerniereConnexion, u.Commentaire, u.StatutAcces, u.DebutAcces, u.FinAcces, accesEffectif(u), u.CodeHash]));
  A.ADMIN_ACCES = [['ADMINISTRATION DES ACCÈS — rôles, droits par feuille, révocation'], [], ['N°', 'Rôle', 'Périmètre']]
    .concat(db.roles.map((r, i) => [i + 1, r.nom, r.perimetre]), [[], ['Feuille', 'Intitulé', 'Rubrique'].concat(db.roles.map(r => r.nom))],
      SEED.sheets.map(s => [s.nom, s.intitule, s.rubrique].concat((db.matrix[s.nom] || []))));
  A.AUDIT_LOG = [["JOURNAL D'AUDIT"], SEED.AUDIT_COLS].concat(db.audit.map(a => SEED.AUDIT_COLS.map(c => a[c])));
  TABLE_NAMES.forEach(t => {                                           // modules 02 et 03 : valeurs saisies + champs calculés
    A[t] = [FIELDS[t].map(f => f.k)].concat(db.data[t].map(r => { const c = calcRow(t, r); return FIELDS[t].map(f => (f.calc ? c[f.k] : (r[f.k] === undefined ? '' : r[f.k]))); }));
  });
  Object.keys(db.raw).forEach(n => {
    const r = db.raw[n];
    A[n] = r.layout === 'free' ? r.rows : [r.headers].concat(r.rows);
  });
  return A;
}
function exportExcel() {
  if (typeof XLSX === 'undefined') return toast('SheetJS est indisponible (connexion Internet requise pour charger la librairie).', 'bad', 6000);
  const A = buildExportAOA();
  const wb = XLSX.utils.book_new();
  let count = 0;
  SHEET_ORDER.forEach(n => {
    if (!A[n]) return;
    const ws = XLSX.utils.aoa_to_sheet(A[n]);
    const w = [];
    A[n].forEach(r => r.forEach((c, i) => { w[i] = Math.min(60, Math.max(w[i] || 8, String(c == null ? '' : c).length + 2)); }));
    ws['!cols'] = w.map(x => ({ wch: x }));
    XLSX.utils.book_append_sheet(wb, ws, n);
    count++;
  });
  audit('Export Excel', 'ACCUEIL', '', '', `${count} feuille(s)`, 'Génération du classeur .xlsx');
  saveDB();
  XLSX.writeFile(wb, `BETON_CONSULT_TOGO_ERP_RH_PAIE_EXPORT_${fileStamp()}.xlsx`);
  toast(`Classeur Excel généré : ${count} feuille(s) (valeurs, sans formules).`, 'ok', 6000);
}
async function resetDemo() {
  const ok = await confirmModal('Réinitialiser la démo', 'Toutes vos modifications et données importées seront supprimées et remplacées par les <strong>données de démonstration</strong> du classeur V9.<br><br>Pensez à exporter une sauvegarde .json avant de continuer.', 'Réinitialiser', 'btn-red');
  if (!ok) return;
  resetStorage();
  ERP_DB = buildDemoDB();
  clearSession();
  PAGES = {}; TV = {};
  LOGIN_MSG = 'Données réinitialisées — reconnectez-vous';
  audit('Réinitialisation', 'ACCUEIL', '', '', 'Données de démonstration', 'Retour aux données du classeur V9');
  saveDB();
  CURRENT = 'ACCUEIL';
  if (location.hash !== '#ACCUEIL') location.hash = '#ACCUEIL';
  render();
  toast('Données de démonstration rechargées.', 'ok');
}

/* ==========================================================================
   SECTION 20 — ÉTAPE 2 : MODULES 02 • RESSOURCES HUMAINES ET 03 • ACTIVITÉ
   Modèle de données, fonctions de dates (équivalents DATEDIF / NETWORKDAYS),
   formules des feuilles calculées et description des colonnes.
   ========================================================================== */
const TABLE_NAMES = ['EMPLOYES', 'REFERENTIEL_PERSONNEL', 'SERVICES', 'FONCTIONS', 'HIERARCHIE', 'CONTRATS', 'CONGES',
  'PROJETS', 'CENTRES_COUTS', 'PRESENCES', 'MISSIONS', 'HEURES_SUP'];
const MODULE02 = RUB_SHEETS['02'];
const MODULE03 = RUB_SHEETS['03'];
let UID = 1;                       // identifiant technique des lignes (jamais exporté)
let CTX = null;                    // index de recherche (réinitialisé à chaque enregistrement)

function buildDemoData() {
  const d = {};
  TABLE_NAMES.forEach(n => {
    const s = SEED2[n];
    d[n] = s.rows.map(r => { const o = { _id: UID++ }; s.cols.forEach((c, i) => { o[c] = r[i] === undefined ? '' : r[i]; }); return o; });
  });
  return d;
}
function ensureIds(db) {
  let max = 0;
  TABLE_NAMES.forEach(n => (db.data[n] || []).forEach(r => { if (r._id > max) max = r._id; }));
  TABLE_NAMES.forEach(n => { db.data[n] = db.data[n] || []; db.data[n].forEach(r => { if (!r._id) r._id = ++max; }); });
  UID = max + 1;
}
const DATA = () => ERP_DB.data;
const norm = s => String(s == null ? '' : s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
const todayISO = () => isoDate(new Date());

/* --------------------------------------------------------------------------
   Dates : équivalents des fonctions Excel
   -------------------------------------------------------------------------- */
function addDaysISO(s, n) { const d = parseDateAny(s); if (!d) return ''; d.setDate(d.getDate() + Number(n)); return isoDate(d); }
function diffDays(a, b) { return Math.round((Date.UTC(b.getFullYear(), b.getMonth(), b.getDate()) - Date.UTC(a.getFullYear(), a.getMonth(), a.getDate())) / 86400000); }
/* DATEDIF(a ; b ; "Y" | "M" | "YM") — mois entiers écoulés */
function datedif(a, b, unit) {
  if (!a || !b || b < a) return NaN;
  let y = b.getFullYear() - a.getFullYear();
  let m = b.getMonth() - a.getMonth();
  if (b.getDate() < a.getDate()) m--;
  if (m < 0) { y--; m += 12; }
  if (unit === 'Y') return y;
  if (unit === 'YM') return m;
  return y * 12 + m;               // "M"
}
/* NETWORKDAYS(a ; b) : jours ouvrés lundi→vendredi, bornes incluses */
function networkdays(a, b) {
  if (!a || !b) return '';
  if (b < a) return -networkdays(b, a);
  let n = 0;
  const d = new Date(a.getFullYear(), a.getMonth(), a.getDate());
  const end = new Date(b.getFullYear(), b.getMonth(), b.getDate());
  while (d <= end) { const w = d.getDay(); if (w !== 0 && w !== 6) n++; d.setDate(d.getDate() + 1); }
  return n;
}
const round1 = x => Math.round(x * 10) / 10;

/* --------------------------------------------------------------------------
   Index de recherche (fonctions, régimes, salariés) — recalculé après chaque enregistrement
   -------------------------------------------------------------------------- */
function ctx() {
  if (CTX) return CTX;
  const d = DATA();
  CTX = {
    fonc: new Map(d.FONCTIONS.map(f => [f.Libelle, f])),
    reg: new Map(ERP_DB.REGIMES.map(r => [r.Type, r])),
    emp: new Map(d.EMPLOYES.map(e => [e.Matricule, e])),
    proj: new Map(d.PROJETS.map(p => [p.ProjetID, p]))
  };
  return CTX;
}
const empName = m => { const e = ctx().emp.get(m); return e ? `${e.Nom} ${e.Prenom}` : ''; };
const populationOf = e => { const r = ctx().reg.get(e.TypeTravailleur); return r ? r.Population : ''; };

/* --------------------------------------------------------------------------
   FORMULES CALCULÉES (équivalents JS des formules du classeur V9)
   -------------------------------------------------------------------------- */
function calcEmploye(r) {
  const c = ctx();
  const ref = periodInfo().dateRef;
  const f = c.fonc.get(r.Poste);
  const reg = c.reg.get(r.TypeTravailleur);
  const has = !!r.Matricule;
  const end = parseDateAny(r.DateSortie) || ref;            // arrêt à la date de sortie si elle existe
  const birth = parseDateAny(r.DateNaissance), hire = parseDateAny(r.DateEmbauche);
  let age = '';
  if (has && birth) { const a = datedif(birth, end, 'Y'); age = isNaN(a) ? '' : a; }
  let ay = '';
  if (has && hire) ay = Math.max(0, round1((end - hire) / 86400000 / 365.25));
  let anc = '';
  if (ay !== '') { const y = datedif(hire, end, 'Y'), m = datedif(hire, end, 'YM'); anc = isNaN(y) ? '' : `${y} an(s) ${m} mois`; }
  let tr = '';
  if (age !== '') tr = age < 25 ? 'Moins de 25 ans' : age < 35 ? '25 à 34 ans' : age < 45 ? '35 à 44 ans' : age < 55 ? '45 à 54 ans' : '55 ans et plus';
  return {
    FonctionID: f ? f.FonctionID : '', Categorie: f ? f.Categorie : '', Age: age, AncienneteAnnees: ay, Anciennete: anc, TrancheAge: tr,
    Population: reg ? reg.Population : '',
    NumOrdre: has ? (parseInt(String(r.Matricule).slice(-4), 10) || 0) : 0,
    PrefixeMatricule: has ? String(r.Matricule).slice(0, 3) : ''
  };
}
function calcContrat(r) {
  const ref = periodInfo().dateRef;
  const start = parseDateAny(r.DateDebut), fin = parseDateAny(r.DateFin);
  const essai = Number(r.DureeEssaiJours) || 0;
  const out = { DateFinEssai: '', JoursAvantEcheance: '', Alerte: '', DureeMois: '', ControleRegime: '' };
  if (start && essai) out.DateFinEssai = addDaysISO(r.DateDebut, essai);                  // DateDebut + DureeEssaiJours
  if (fin) out.JoursAvantEcheance = diffDays(ref, fin);                                    // DateFin − DateReference
  const j = out.JoursAvantEcheance;
  if (r.Statut === 'Terminé') out.Alerte = 'Terminé';
  else if (!fin) out.Alerte = 'Durée indéterminée';
  else if (j < 0) out.Alerte = 'ÉCHU';
  else if (j <= (Number(r.DateAlerteJours) || 0)) out.Alerte = 'À RENOUVELER';
  else out.Alerte = 'En cours';
  if (start && fin) { const m = datedif(start, fin, 'M'); out.DureeMois = isNaN(m) ? '' : m; }
  if (out.DureeMois !== '') {
    const reg = ctx().reg.get(r.TypeContrat);
    const max = reg ? reg.DureeMax : '';
    out.ControleRegime = (max === '' || max == null || isNaN(Number(max))) ? 'OK' : (out.DureeMois > Number(max) ? 'Durée > maximum' : 'OK');
  }
  return out;
}
function calcConge(r) {
  const a = parseDateAny(r.DateDebut), b = parseDateAny(r.DateFin);
  if (!a || !b) return { JoursDemandes: '', JoursOuvres: '' };
  return { JoursDemandes: diffDays(a, b) + 1, JoursOuvres: networkdays(a, b) };
}
function calcHeuresSup(r) {
  const d = parseDateAny(r.Date);
  const out = { Mois: d ? d.getMonth() + 1 : '', Annee: d ? d.getFullYear() : '', TauxHoraire: '', Montant: '' };
  const e = ctx().emp.get(r.Matricule);
  if (e && Number(e.SalaireBase) > 0) {
    out.TauxHoraire = Math.round((Number(e.SalaireBase) / 173.33) * 100) / 100;          // SalaireBase / 173,33
    const coef = r.Coefficient === '' || r.Coefficient == null ? Number(param('TauxHeureSupplementaire')) || 1.15 : Number(r.Coefficient);
    if (r.Heures !== '' && !isNaN(Number(r.Heures))) out.Montant = Math.round(Number(r.Heures) * out.TauxHoraire * coef);
  }
  return out;
}
const CALCS = { EMPLOYES: calcEmploye, CONTRATS: calcContrat, CONGES: calcConge, HEURES_SUP: calcHeuresSup };
const calcRow = (t, r) => (CALCS[t] ? CALCS[t](r) : {});

/* --------------------------------------------------------------------------
   DESCRIPTION DES COLONNES (ordre exact des colonnes du classeur V9)
   k : nom · kind : text|int|dec|date|list|mat · calc : colonne calculée (gris) · ro : figée
   -------------------------------------------------------------------------- */
const listRef = name => (ERP_DB.LISTES_REFERENCE[name] || []);
const OPT = {
  sexe: () => ['M', 'F', 'Autre'],
  statutEmp: () => ['Actif', 'Suspendu', 'Sorti', 'À compléter'],
  services: () => DATA().SERVICES.map(s => s.ServiceID),
  projets: () => DATA().PROJETS.map(p => p.ProjetID),
  postes: () => DATA().FONCTIONS.map(f => f.Libelle),
  types: () => ERP_DB.REGIMES.map(r => r.Type),
  regimesSoc: () => ERP_DB.REGIMES_SOCIAUX.map(r => r.Regime),
  statutContrat: () => ['En préparation', 'À signer', 'En cours', 'Suspendu', 'Terminé', 'Rupture'],
  typeConge: () => ['Congé annuel', 'Congé maladie', 'Permission', 'Absence autorisée', 'Absence non rémunérée', 'Autre'],
  statutConge: () => ['En attente', 'Approuvé', 'Refusé', 'Annulé'],
  validation: () => ['En attente', 'Validé', 'Refusé'],
  famSvc: () => ['Direction', 'Production', 'Support'],
  oui: () => ['Oui', 'Non'],
  rattach: () => ['À confirmer', 'Confirmé', 'Provisoire']
};
const F_ = (k, kind, o = {}) => Object.assign({ k, kind }, o);
const FIELDS = {
  EMPLOYES: [
    F_('Matricule', 'text', { ro: true, w: 128 }), F_('Nom', 'text', { w: 130, req: true }), F_('Prenom', 'text', { w: 120, req: true }),
    F_('Sexe', 'list', { opts: OPT.sexe, w: 64, req: true }), F_('DateEmbauche', 'date', { w: 130, req: true }),
    F_('FonctionID', 'text', { calc: true, w: 92 }), F_('ServiceID', 'list', { opts: OPT.services, w: 92, req: true }),
    F_('Banque', 'list', { opts: () => listRef('Banques'), blank: true, w: 112 }), F_('Compte', 'text', { w: 140 }),
    F_('SalaireBase', 'int', { w: 112, req: true, min: 0 }), F_('CNSS', 'text', { w: 130 }),
    F_('ProjetPrincipal', 'list', { opts: OPT.projets, blank: true, w: 108 }), F_('Statut', 'list', { opts: OPT.statutEmp, w: 108, req: true }),
    F_('Poste', 'list', { opts: OPT.postes, w: 240, req: true }), F_('TypeTravailleur', 'list', { opts: OPT.types, w: 220, req: true }),
    F_('Categorie', 'text', { calc: true, w: 150 }), F_('DateNaissance', 'date', { w: 130 }),
    F_('Age', 'int', { calc: true, w: 60 }), F_('AncienneteAnnees', 'dec', { calc: true, w: 110, dec: 1 }),
    F_('Anciennete', 'text', { calc: true, w: 130 }), F_('TrancheAge', 'text', { calc: true, w: 130 }),
    F_('Nationalite', 'list', { opts: () => listRef('Nationalités'), blank: true, w: 120 }),
    F_('NiveauEtudes', 'list', { opts: () => listRef("Niveaux d'études"), blank: true, w: 200 }),
    F_('RegimeSocial', 'list', { opts: OPT.regimesSoc, w: 150 }), F_('Population', 'text', { calc: true, w: 90 }),
    F_('DateSortie', 'date', { w: 130 }), F_('MotifSortie', 'list', { opts: () => listRef('Motifs de sortie'), blank: true, w: 170 }),
    F_('Origine', 'text', { w: 250 }), F_('NumOrdre', 'int', { calc: true, w: 82, plain: true }), F_('PrefixeMatricule', 'text', { calc: true, w: 110 }),
    F_('Remarque', 'text', { w: 380 })
  ],
  REFERENTIEL_PERSONNEL: [
    F_('N°', 'int', { w: 56, plain: true }), F_('Poste / Fonction communiquée', 'text', { w: 240 }), F_('Titulaire communiqué', 'text', { w: 190 }),
    F_('Famille organisationnelle', 'text', { w: 190 }), F_('Statut / traitement', 'text', { w: 180 }), F_('Matricule réel', 'text', { w: 130 }),
    F_('Service confirmé', 'text', { w: 170 }), F_('Classification', 'text', { w: 150 }), F_('Type contrat', 'text', { w: 160 }),
    F_('Date embauche', 'date', { w: 130 }), F_('Salaire de base', 'int', { w: 120, min: 0 }), F_('Régime social', 'text', { w: 130 }),
    F_('Observation', 'text', { w: 330 }), F_('Intégration dans EMPLOYES', 'text', { w: 360 })
  ],
  SERVICES: [F_('ServiceID', 'text', { w: 110, re: /^S\d{3}$/, reMsg: 'Format S001.' }), F_('Libelle', 'text', { w: 360, req: true }), F_('Famille', 'list', { opts: OPT.famSvc, w: 170, req: true })],
  FONCTIONS: [F_('FonctionID', 'text', { w: 110, re: /^F\d{3}$/, reMsg: 'Format F001.' }), F_('Libelle', 'text', { w: 340, req: true }), F_('FamilleMetiers', 'text', { w: 200 }),
    F_('Categorie', 'text', { w: 200 }), F_('SalaireIndicatif', 'int', { w: 140, min: 0 })],
  HIERARCHIE: [F_('ID', 'text', { w: 100 }), F_('Poste', 'text', { w: 250 }), F_('Titulaire', 'text', { w: 200 }), F_('Service / famille', 'text', { w: 190 }),
    F_('Supérieur hiérarchique', 'text', { w: 220 }), F_("Date d'effet", 'date', { w: 130 }), F_('Statut de rattachement', 'list', { opts: OPT.rattach, w: 170 }), F_('Commentaire', 'text', { w: 360 })],
  CONTRATS: [
    F_('ContratID', 'text', { ro: true, w: 170 }), F_('Matricule', 'mat', { w: 128, req: true }), F_('TypeContrat', 'list', { opts: OPT.types, w: 220, req: true }),
    F_('DateSignature', 'date', { w: 130 }), F_('DateDebut', 'date', { w: 130, req: true }), F_('DateFin', 'date', { w: 130 }),
    F_('DureeEssaiJours', 'int', { w: 120, min: 0, max: 365 }), F_('DateFinEssai', 'date', { calc: true, w: 130 }),
    F_('Poste', 'list', { opts: OPT.postes, w: 240 }), F_('SalaireBrutMensuel', 'int', { w: 130, min: 0 }), F_('LieuTravail', 'text', { w: 150 }),
    F_('Statut', 'list', { opts: OPT.statutContrat, w: 120, req: true }), F_('DateAlerteJours', 'int', { w: 120, min: 0, max: 365 }),
    F_('JoursAvantEcheance', 'int', { calc: true, w: 130 }), F_('Alerte', 'text', { calc: true, w: 150 }), F_('LienDocument', 'text', { w: 220 }),
    F_('Commentaire', 'text', { w: 340 }), F_('DureeMois', 'int', { calc: true, w: 100 }), F_('ControleRegime', 'text', { calc: true, w: 150 })
  ],
  CONGES: [
    F_('DemandeID', 'text', { ro: true, w: 140 }), F_('Matricule', 'mat', { w: 128, req: true }), F_('TypeConge', 'list', { opts: OPT.typeConge, w: 170, req: true }),
    F_('DateDemande', 'date', { w: 130 }), F_('DateDebut', 'date', { w: 130, req: true }), F_('DateFin', 'date', { w: 130, req: true }),
    F_('JoursDemandes', 'int', { calc: true, w: 110 }), F_('JoursOuvres', 'int', { calc: true, w: 100 }), F_('Statut', 'list', { opts: OPT.statutConge, w: 112, req: true }),
    F_('Validateur', 'text', { w: 230 }), F_('DateValidation', 'date', { w: 130 }), F_('Commentaire', 'text', { w: 320 })
  ],
  PROJETS: [F_('ProjetID', 'text', { w: 110, re: /^PRJ\d{3}$/, reMsg: 'Format PRJ001.' }), F_('Libelle', 'text', { w: 520, req: true }), F_('Budget', 'int', { w: 170, min: 0 })],
  CENTRES_COUTS: [F_('CentreCoutID', 'text', { w: 140 }), F_('Libelle', 'text', { w: 480 }), F_('Responsable', 'text', { w: 190 }), F_('ProjetID', 'list', { opts: OPT.projets, w: 110 }),
    F_('Actif', 'list', { opts: OPT.oui, w: 90 })],
  PRESENCES: [F_('Matricule', 'mat', { w: 128, req: true }), F_('Mois', 'int', { w: 70, min: 1, max: 12 }), F_('Presence', 'int', { w: 90, min: 0, max: 31 }),
    F_('Annee', 'int', { w: 80, min: 2000, max: 2100, plain: true }), F_('JoursAbsence', 'int', { w: 110, min: 0, max: 31 }), F_('JoursConge', 'int', { w: 100, min: 0, max: 31 }),
    F_('Commentaire', 'text', { w: 340 }), F_('Validation', 'list', { opts: OPT.validation, w: 120 })],
  MISSIONS: [F_('Matricule', 'mat', { w: 128, req: true }), F_('ProjetID', 'list', { opts: OPT.projets, w: 108, req: true }), F_('MontantMission', 'int', { w: 130, min: 0 }),
    F_('Mois', 'int', { w: 70, min: 1, max: 12 }), F_('Annee', 'int', { w: 80, min: 2000, max: 2100, plain: true }), F_('LibelleMission', 'text', { w: 300 }),
    F_('DateDebut', 'date', { w: 130 }), F_('DateFin', 'date', { w: 130 }), F_('Validation', 'list', { opts: OPT.validation, w: 120 })],
  HEURES_SUP: [F_('ID', 'text', { ro: true, w: 130 }), F_('Matricule', 'mat', { w: 128, req: true }), F_('Date', 'date', { w: 130, req: true }),
    F_('Mois', 'int', { calc: true, w: 70 }), F_('Annee', 'int', { calc: true, w: 80, plain: true }), F_('Heures', 'dec', { w: 90, min: 0.25, max: 24, dec: 2, req: true }),
    F_('Coefficient', 'dec', { w: 110, min: 1, max: 5, dec: 2 }), F_('TauxHoraire', 'dec', { calc: true, w: 110, dec: 2 }), F_('Montant', 'int', { calc: true, w: 110 }),
    F_('ProjetID', 'list', { opts: OPT.projets, w: 108 }), F_('Validation', 'list', { opts: OPT.validation, w: 120 })]
};
const field = (t, k) => FIELDS[t].find(f => f.k === k);
const INPUT_COLS = t => FIELDS[t].filter(f => !f.calc).map(f => f.k);

/* Libellés d'interface, volumes de page, recherche et filtres de chaque feuille */
const TBL = {
  EMPLOYES: { key: 'Matricule', size: 50, add: '+ Nouveau dossier', modal: true, search: r => `${r.Matricule} ${r.Nom} ${r.Prenom}`,
    filters: [{ id: 'Statut', label: 'Statut', field: 'Statut', opts: OPT.statutEmp }, { id: 'ServiceID', label: 'Service', field: 'ServiceID', opts: OPT.services, show: v => { const s = DATA().SERVICES.find(x => x.ServiceID === v); return s ? `${v} — ${s.Libelle}` : v; } },
      { id: 'TypeTravailleur', label: 'Type de travailleur', field: 'TypeTravailleur', opts: OPT.types }] },
  REFERENTIEL_PERSONNEL: { key: 'N°', size: 100, add: '+ Ajouter un poste', search: r => `${r['Poste / Fonction communiquée']} ${r['Titulaire communiqué']} ${r['Matricule réel']}`, filters: [] },
  SERVICES: { key: 'ServiceID', size: 100, add: '+ Ajouter un service', search: r => `${r.ServiceID} ${r.Libelle}`, filters: [] },
  FONCTIONS: { key: 'FonctionID', size: 60, add: '+ Ajouter un poste', search: r => `${r.FonctionID} ${r.Libelle} ${r.FamilleMetiers} ${r.Categorie}`, filters: [] },
  HIERARCHIE: { key: 'ID', size: 100, add: '+ Ajouter une ligne', search: r => `${r.ID} ${r.Poste} ${r.Titulaire}`, filters: [] },
  CONTRATS: { key: 'ContratID', size: 50, add: '+ Nouveau contrat', modal: true, search: r => `${r.ContratID} ${r.Matricule} ${empName(r.Matricule)}`,
    filters: [{ id: 'Alerte', label: 'Alerte', field: 'Alerte', calc: true, opts: () => ['ÉCHU', 'À RENOUVELER', 'En cours', 'Durée indéterminée', 'Terminé'] },
      { id: 'Statut', label: 'Statut', field: 'Statut', opts: OPT.statutContrat }, { id: 'TypeContrat', label: 'Type de contrat', field: 'TypeContrat', opts: OPT.types },
      { id: 'ControleRegime', label: 'Contrôle régime', field: 'ControleRegime', calc: true, opts: () => ['Durée > maximum', 'OK'] }] },
  CONGES: { key: 'DemandeID', size: 50, add: '+ Nouvelle demande', modal: true, search: r => `${r.DemandeID} ${r.Matricule} ${empName(r.Matricule)}`,
    filters: [{ id: 'Statut', label: 'Statut', field: 'Statut', opts: OPT.statutConge }, { id: 'TypeConge', label: 'Type', field: 'TypeConge', opts: OPT.typeConge }] },
  PROJETS: { key: 'ProjetID', size: 100, add: '+ Ajouter un projet', search: r => `${r.ProjetID} ${r.Libelle}`, filters: [] },
  CENTRES_COUTS: { key: 'CentreCoutID', size: 100, add: '+ Ajouter un centre de coûts', search: r => `${r.CentreCoutID} ${r.Libelle} ${r.ProjetID}`, filters: [] },
  PRESENCES: { key: 'Matricule', size: 50, add: '+ Ajouter une exception de présence', modal: true, search: r => `${r.Matricule} ${empName(r.Matricule)}`,
    filters: [{ id: 'Mois', label: 'Mois', field: 'Mois', opts: () => Array.from({ length: 12 }, (_, i) => String(i + 1)), show: v => `${pad(v)} — ${MONTHS[v - 1]}` },
      { id: 'Annee', label: 'Année', field: 'Annee', opts: () => ['2025', '2026', '2027'] }, { id: 'Validation', label: 'Validation', field: 'Validation', opts: OPT.validation }] },
  MISSIONS: { key: 'Matricule', size: 50, add: '+ Nouvelle mission', modal: true, search: r => `${r.Matricule} ${empName(r.Matricule)} ${r.LibelleMission}`,
    filters: [{ id: 'Validation', label: 'Validation', field: 'Validation', opts: OPT.validation }, { id: 'ProjetID', label: 'Projet', field: 'ProjetID', opts: OPT.projets }] },
  HEURES_SUP: { key: 'ID', size: 50, add: '+ Nouvelle saisie', modal: true, search: r => `${r.ID} ${r.Matricule} ${empName(r.Matricule)}`,
    filters: [{ id: 'Mois', label: 'Mois', field: 'Mois', calc: true, opts: () => Array.from({ length: 12 }, (_, i) => String(i + 1)), show: v => `${pad(v)} — ${MONTHS[v - 1]}` },
      { id: 'Annee', label: 'Année', field: 'Annee', calc: true, opts: () => ['2025', '2026', '2027'] }, { id: 'Validation', label: 'Validation', field: 'Validation', opts: OPT.validation }] }
};
const VALIDATION_TABLES = ['PRESENCES', 'MISSIONS', 'HEURES_SUP'];
const SUBTITLES = {
  EMPLOYES: 'Dossiers du personnel — 31 colonnes. Le poste renseigne la fonction et la catégorie ; âge, ancienneté et tranche d\'âge se calculent à la date de référence.',
  REFERENTIEL_PERSONNEL: 'Postes et titulaires communiqués dans le cahier des charges — correspondance avec les dossiers EMPLOYES.',
  SERVICES: 'Services de l\'entreprise (S001 à S015) — alimentent la liste « ServiceID » des dossiers du personnel.',
  FONCTIONS: 'Catalogue des postes (F001 à F115) — toute fonction ajoutée apparaît aussitôt dans la liste « Poste » de EMPLOYES.',
  HIERARCHIE: 'Organigramme : rattachement hiérarchique des postes et titulaires (ORG-001 à ORG-030).',
  CONTRATS: 'Suivi des contrats et alertes juridiques — l\'échéance est comparée à la date de référence et la durée au maximum du régime.',
  CONGES: 'Demandes de congés et validation par la Direction des Ressources Humaines.',
  PROJETS: 'Projets et budgets (PRJ001 à PRJ012) — PRJ000 regroupe les frais généraux hors projet.',
  CENTRES_COUTS: 'Centres de coûts rattachés aux projets — utilisés par la ventilation analytique.',
  PRESENCES: 'Pointage mensuel — les exceptions de présence se saisissent ici ; sans ligne, la présence par défaut s\'applique.',
  MISSIONS: 'Frais et ordres de mission terrain — seuls les montants validés sont payés.',
  HEURES_SUP: 'Heures supplémentaires — taux horaire = salaire de base ÷ 173,33 ; montant = heures × taux × coefficient.'
};
const PRESENCE_RAPPEL = 'Sans ligne de présence saisie pour le mois, les salariés « Actif » des régimes à présence par défaut (CDI, CDD, Stage, Alternance, Consultance interne, Intérim) sont payés sur 30 jours.';

/* ==========================================================================
   SECTION 21 — MOTEUR DE TABLEAUX (filtres, pagination, édition en ligne)
   ========================================================================== */
let TV = {};                                      // état de chaque feuille : recherche, page, filtres

function tvState(name) {
  if (!TV[name]) {
    TV[name] = { q: '', page: 0, f: {} };
    if (name === 'PRESENCES' || name === 'HEURES_SUP') { const pi = periodInfo(); TV[name].f.Mois = String(pi.mois); TV[name].f.Annee = String(pi.annee); }
  }
  return TV[name];
}
const rowKey = (t, r) => t === 'PRESENCES' ? `${r.Matricule} ${r.Mois}/${r.Annee}` : t === 'MISSIONS' ? `${r.Matricule} ${r.ProjetID} ${r.Mois}/${r.Annee}` : r[TBL[t].key];

function filteredRows(name) {
  const meta = TBL[name], st = tvState(name), q = norm(st.q.trim());
  return DATA()[name].filter(r => {
    if (q && !norm(meta.search(r)).includes(q)) return false;
    for (const f of meta.filters) {
      const want = st.f[f.id];
      if (want == null || want === '') continue;
      const cur = f.calc ? calcRow(name, r)[f.field] : r[f.field];
      if (String(cur) !== String(want)) return false;
    }
    return true;
  });
}

/* Affichage d'une cellule calculée (pastilles ● ◆ ▲ pour les alertes) */
function calcDisplay(t, k, v) {
  if (v === '' || v == null) return '';
  if (t === 'CONTRATS' && k === 'Alerte') {
    return v === 'ÉCHU' ? dot('bad', esc(v)) : v === 'À RENOUVELER' ? dot('warn', esc(v)) : v === 'En cours' ? dot('ok', esc(v)) : `<span class="chip grey">${esc(v)}</span>`;
  }
  if (t === 'CONTRATS' && k === 'ControleRegime') return v === 'OK' ? dot('ok', 'OK') : dot('bad', esc(v));
  const f = field(t, k);
  if (f.kind === 'int') return f.plain ? String(v) : fmtNum(v, 0);
  if (f.kind === 'dec') return f.plain ? String(v) : fmtNum(v, f.dec == null ? 2 : f.dec);
  if (f.kind === 'date') return esc(isoToFr(v));
  return esc(v);
}
/* Champ de saisie d'un tableau (fond jaune) */
function tctl(t, row, f, ed, opts) {
  const a = `data-t="${t}" data-id="${row._id}" data-f="${esc(f.k)}" data-k="${f.kind}"`;
  const dis = ed ? '' : ' disabled';
  const v = row[f.k];
  if (f.kind === 'list') {
    let list = opts[f.k];
    if (v !== '' && v != null && !list.includes(v)) list = list.concat([v]);
    const blank = f.blank || v === '' || v == null;
    return `<select class="in" ${a}${dis}>${blank ? '<option value=""></option>' : ''}${list.map(x => `<option value="${esc(x)}"${x === v ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select>`;
  }
  if (f.kind === 'date') return `<input type="date" class="in" ${a} value="${esc(v || '')}"${dis}>`;
  if (f.kind === 'mat') return `<input type="text" class="in" ${a} value="${esc(v)}" list="dlMat" title="${esc(empName(v))}"${dis} autocomplete="off">`;
  const num = f.kind === 'int' || f.kind === 'dec';
  const shownV = v === '' || v == null ? '' : (f.kind === 'int' ? (f.plain ? String(v) : fmtNum(v, 0)) : f.kind === 'dec' ? fmtNum(v, f.dec == null ? 2 : f.dec) : v);
  return `<input type="text" class="in${num ? ' num' : ''}" ${a} value="${esc(shownV)}"${dis} autocomplete="off">`;
}

function actionsHtml(name, r, ed) {
  const b = [];
  if (TBL[name].modal) b.push(`<button class="icon-btn ok" data-tact="${ed ? 'edit' : 'view'}" data-t="${name}" data-id="${r._id}" title="${ed ? 'Modifier (formulaire)' : 'Consulter'}">${ed ? '✏' : '👁'}</button>`);
  if (ed) {
    const st = name === 'CONGES' ? r.Statut : r.Validation;
    if (name === 'CONGES' && st === 'En attente') b.push(`<button class="btn btn-green btn-small" data-tact="approve" data-t="${name}" data-id="${r._id}" title="Approuver la demande">✔ Approuver</button><button class="btn btn-red btn-small" data-tact="reject" data-t="${name}" data-id="${r._id}" title="Refuser la demande">✖ Refuser</button>`);
    if (VALIDATION_TABLES.includes(name) && st === 'En attente') b.push(`<button class="icon-btn ok" data-tact="approve" data-t="${name}" data-id="${r._id}" title="Valider">✔</button><button class="icon-btn" data-tact="reject" data-t="${name}" data-id="${r._id}" title="Refuser">✖</button>`);
    b.push(`<button class="icon-btn" data-tact="del" data-t="${name}" data-id="${r._id}" title="Supprimer la ligne">🗑</button>`);
  }
  return b.join('');
}
function actionsWidth(name, ed) {
  if (!ed) return TBL[name].modal ? 46 : 0;
  if (name === 'CONGES') return 236;
  return TBL[name].modal ? (VALIDATION_TABLES.includes(name) ? 120 : 92) : (VALIDATION_TABLES.includes(name) ? 84 : 48);
}

function tableBodyHtml(name) {
  const meta = TBL[name], st = tvState(name), ed = canEdit(name);
  const rows = filteredRows(name);
  const pages = Math.max(1, Math.ceil(rows.length / meta.size));
  if (st.page >= pages) st.page = pages - 1;
  if (st.page < 0) st.page = 0;
  const slice = rows.slice(st.page * meta.size, st.page * meta.size + meta.size);
  const opts = {};
  FIELDS[name].forEach(f => { if (f.kind === 'list') opts[f.k] = f.opts(); });
  const aw = actionsWidth(name, ed);
  const head = (aw ? `<th class="stk1" style="min-width:${aw}px;width:${aw}px">Actions</th>` : '') +
    FIELDS[name].map((f, i) => `<th class="${f.calc ? 'calc' : ''}${i === 0 ? ' stk2' : ''}" style="min-width:${f.w}px">${esc(f.k)}</th>`).join('');
  const body = slice.map(r => {
    const c = calcRow(name, r);
    const tds = FIELDS[name].map((f, i) => {
      const stk = i === 0 ? ' stk2' : '';
      if (f.calc) return `<td class="cell-calc${stk}${f.kind === 'int' || f.kind === 'dec' ? ' num' : ''}" data-cc="${name}:${r._id}:${f.k}">${calcDisplay(name, f.k, c[f.k])}</td>`;
      if (f.ro) return `<td class="cell-calc${stk}">${esc(r[f.k])}</td>`;
      return `<td class="cell-in${stk}">${tctl(name, r, f, ed, opts)}</td>`;
    }).join('');
    return `<tr>${aw ? `<td class="stk1 row-actions" style="min-width:${aw}px">${actionsHtml(name, r, ed)}</td>` : ''}${tds}</tr>`;
  }).join('');
  let chips = `<span class="chip grey">${fmtNum(rows.length)} ligne(s) sur ${fmtNum(DATA()[name].length)}</span>`;
  if (name === 'EMPLOYES') {
    const n = s => rows.filter(r => r.Statut === s).length;
    chips += ` <span class="chip ok">● ${n('Actif')} actif(s)</span> <span class="chip warn">◆ ${n('Suspendu')} suspendu(s)</span> <span class="chip grey">${n('Sorti')} sorti(s)</span>`;
  }
  if (name === 'PROJETS') chips += ` <span class="chip ok" id="tvTotal">Total des budgets : ${fmtNum(DATA().PROJETS.reduce((s, p) => s + (Number(p.Budget) || 0), 0))} FCFA</span>`;
  if (name === 'CONTRATS') {
    const al = DATA().CONTRATS.map(r => calcContrat(r).Alerte);
    chips += ` <span class="chip bad">▲ ${al.filter(a => a === 'ÉCHU').length} échu(s)</span> <span class="chip warn">◆ ${al.filter(a => a === 'À RENOUVELER').length} à renouveler</span>`;
  }
  if (name === 'CONGES') chips += ` <span class="chip warn">◆ ${DATA().CONGES.filter(r => r.Statut === 'En attente').length} en attente</span>`;
  if (VALIDATION_TABLES.includes(name)) chips += ` <span class="chip warn">◆ ${rows.filter(r => r.Validation === 'En attente').length} en attente de validation</span>`;
  if (name === 'REFERENTIEL_PERSONNEL') {
    const present = DATA().REFERENTIEL_PERSONNEL.filter(r => ctx().emp.has(r['Matricule réel'])).length;
    chips += ` <span class="chip ${present === DATA().REFERENTIEL_PERSONNEL.length ? 'ok' : 'warn'}">${present === DATA().REFERENTIEL_PERSONNEL.length ? '●' : '◆'} ${present} / ${DATA().REFERENTIEL_PERSONNEL.length} matricules présents dans EMPLOYES</span>`;
  }
  const pager = pages > 1 ? `<div class="tv-pager"><button class="btn btn-grey btn-small" data-tact="page" data-t="${name}" data-d="-1" ${st.page === 0 ? 'disabled' : ''}>◀</button>
      <span>Page ${st.page + 1} / ${pages}</span><button class="btn btn-grey btn-small" data-tact="page" data-t="${name}" data-d="1" ${st.page >= pages - 1 ? 'disabled' : ''}>▶</button></div>` : '';
  return `<div class="tv-head">${chips}</div><div class="table-wrap"><table class="xl wide" style="--act-w:${aw}px"><thead><tr>${head}</tr></thead>
    <tbody>${body || `<tr><td class="ro" colspan="${FIELDS[name].length + 1}">Aucune ligne ne correspond aux filtres.</td></tr>`}</tbody></table></div>${pager}`;
}
const refreshBody = name => { if (!hasDOM) return; const el = document.getElementById('tvBody'); if (el && CURRENT === name) el.innerHTML = tableBodyHtml(name); };

function viewTable(name) {
  const ed = canEdit(name), meta = TBL[name], st = tvState(name);
  let html = sheetBanner(name) + sheetSub(SUBTITLES[name]) + legendHtml(ed);
  if (name === 'PRESENCES') html += `<div class="notice info">${esc(PRESENCE_RAPPEL)}</div>`;
  if (name === 'HEURES_SUP') html += `<div class="notice info">Coefficient par défaut : <strong>${esc(fmtNum(param('TauxHeureSupplementaire'), 2))}</strong> (lu dans PARAMETRES) · TauxHoraire = SalaireBase ÷ 173,33 · Montant = Heures × TauxHoraire × Coefficient.</div>`;
  if (name === 'CONTRATS') html += `<div class="notice info">Alertes calculées à la date de référence <strong>${esc(isoToFr(isoDate(periodInfo().dateRef)))}</strong> : ${dot('bad', 'ÉCHU')} · ${dot('warn', 'À RENOUVELER')} (échéance dans le délai d'alerte) · ${dot('ok', 'En cours')}. Le contrôle régime compare la durée au maximum du régime (REGIMES_PERSONNEL).</div>`;
  const filters = meta.filters.map(f => {
    const o = f.opts();
    return `<label class="tv-f">${esc(f.label)} <select class="in" data-tf="${f.id}" data-t="${name}"><option value="">Tous</option>${o.map(v => `<option value="${esc(v)}"${String(st.f[f.id]) === String(v) ? ' selected' : ''}>${esc(f.show ? f.show(v) : v)}</option>`).join('')}</select></label>`;
  }).join('');
  const extra = (name === 'PRESENCES' && ed) ? '<button class="btn btn-green" data-tact="validate-all" data-t="PRESENCES">✔ Valider tout</button>' : '';
  const add = ed ? `<button class="btn btn-teal" data-tact="add" data-t="${name}">${esc(meta.add)}</button>` : '';
  const needMat = FIELDS[name].some(f => f.kind === 'mat') || name === 'EMPLOYES';
  const dl = needMat ? `<datalist id="dlMat">${DATA().EMPLOYES.map(e => `<option value="${esc(e.Matricule)}">${esc(e.Nom + ' ' + e.Prenom)}</option>`).join('')}</datalist>` : '';
  html += `<div class="tv-bar"><input type="search" class="in tv-search" placeholder="Rechercher…" value="${esc(st.q)}" data-tsearch="${name}" autocomplete="off">${filters}<span class="tv-spacer"></span>${extra}${add}</div>
    ${dl}${wrapMode(ed, `<div class="panel no-pad"><div class="panel-body" id="tvBody">${tableBodyHtml(name)}</div></div>`)}`;
  return html;
}

/* ==========================================================================
   SECTION 22 — ÉDITION EN LIGNE, AJOUT, SUPPRESSION, VALIDATION
   ========================================================================== */
const UNIQUE_KEY = { SERVICES: 'ServiceID', FONCTIONS: 'FonctionID', PROJETS: 'ProjetID', CENTRES_COUTS: 'CentreCoutID', HIERARCHIE: 'ID', CONGES: 'DemandeID', HEURES_SUP: 'ID', CONTRATS: 'ContratID' };

/* Nombre de lignes qui référencent une valeur (intégrité des listes déroulantes) */
function refCount(t, row, k) {
  const d = DATA(), v = row[k];
  if (t === 'SERVICES' && k === 'ServiceID') return d.EMPLOYES.filter(e => e.ServiceID === v).length;
  if (t === 'FONCTIONS' && k === 'Libelle') return d.EMPLOYES.filter(e => e.Poste === v).length + d.CONTRATS.filter(c => c.Poste === v).length;
  if (t === 'PROJETS' && k === 'ProjetID') return d.EMPLOYES.filter(e => e.ProjetPrincipal === v).length + d.MISSIONS.filter(m => m.ProjetID === v).length + d.HEURES_SUP.filter(h => h.ProjetID === v).length + d.CENTRES_COUTS.filter(c => c.ProjetID === v).length;
  return 0;
}
function validateCell(t, row, f, value) {
  const empty = value === '' || value == null;
  if (f.req && empty) return 'Valeur obligatoire.';
  if (f.re && !empty && !f.re.test(String(value))) return f.reMsg || 'Format invalide.';
  const d = DATA();
  if (UNIQUE_KEY[t] === f.k && !empty && d[t].some(r => r._id !== row._id && r[f.k] === value)) return 'Cet identifiant existe déjà.';
  if (t === 'FONCTIONS' && f.k === 'Libelle' && d.FONCTIONS.some(r => r._id !== row._id && norm(r.Libelle) === norm(value))) return 'Ce poste existe déjà dans le catalogue.';
  if (f.kind === 'mat' && !empty && !ctx().emp.has(value)) return 'Matricule inconnu (absent de EMPLOYES).';
  if ((t === 'CONTRATS' || t === 'CONGES' || t === 'MISSIONS') && (f.k === 'DateFin' || f.k === 'DateDebut')) {
    const a = f.k === 'DateDebut' ? value : row.DateDebut, b = f.k === 'DateFin' ? value : row.DateFin;
    if (a && b && b < a) return 'La date de fin doit être postérieure ou égale à la date de début.';
  }
  if (t === 'EMPLOYES' && f.k === 'DateSortie' && value && row.DateEmbauche && value < row.DateEmbauche) return "La date de sortie précède la date d'embauche.";
  if (t === 'EMPLOYES' && f.k === 'DateNaissance' && value && row.DateEmbauche && value >= row.DateEmbauche) return "La date de naissance doit précéder l'embauche.";
  if (row._id != null && refCount(t, row, f.k) > 0 && (f.k === 'ServiceID' || f.k === 'ProjetID' || (t === 'FONCTIONS' && f.k === 'Libelle')) && value !== row[f.k])
    return `Valeur utilisée par ${refCount(t, row, f.k)} ligne(s) : modification impossible.`;
  return null;
}
const parseKind = f => (f.kind === 'mat' || f.kind === 'list') ? (f.kind === 'list' ? 'list' : 'text') : f.kind;

/* Modifie une cellule : droits, saisie, validation, audit, sauvegarde */
function editCell(t, row, f, raw) {
  if (!canEdit(t)) return { ok: false, msg: 'Droit insuffisant : feuille en lecture seule pour votre rôle.' };
  if (f.ro || f.calc) return { ok: false, msg: 'Champ calculé ou figé : modification impossible.' };
  const pr = parseInput(parseKind(f), raw, { min: f.min, max: f.max });
  if (!pr.ok) return pr;
  const err = validateCell(t, row, f, pr.value);
  if (err) return { ok: false, msg: err };
  const old = row[f.k];
  if (old === pr.value) return { ok: true, same: true, value: old };
  row[f.k] = pr.value;
  audit('Modification', t, rowKey(t, row), old, pr.value, f.k);
  saveDB();
  return { ok: true, value: pr.value, old };
}
function updateRowCalc(t, row) {
  const c = calcRow(t, row);
  FIELDS[t].filter(f => f.calc).forEach(f => {
    const td = document.querySelector(`td[data-cc="${t}:${row._id}:${f.k}"]`);
    if (td) td.innerHTML = calcDisplay(t, f.k, c[f.k]);
  });
}
function onTableChange(el) {
  const { t, id, f } = el.dataset;
  const row = DATA()[t].find(r => r._id === Number(id));
  const fld = field(t, f);
  if (!row || !fld) return;
  const res = editCell(t, row, fld, el.value);
  if (!res.ok) {
    el.classList.add('invalid');
    toast(res.msg, 'bad');
    const v = row[f];
    el.value = fld.kind === 'int' ? (v === '' || v == null ? '' : (fld.plain ? String(v) : fmtNum(v, 0))) : fld.kind === 'dec' ? (v === '' || v == null ? '' : fmtNum(v, fld.dec == null ? 2 : fld.dec)) : (v == null ? '' : v);
    setTimeout(() => el.classList.remove('invalid'), 1600);
    return;
  }
  el.classList.remove('invalid');
  if (res.same) return;
  if (fld.kind === 'int') el.value = res.value === '' ? '' : (fld.plain ? String(res.value) : fmtNum(res.value, 0));
  if (fld.kind === 'dec') el.value = res.value === '' ? '' : fmtNum(res.value, fld.dec == null ? 2 : fld.dec);
  if (fld.kind === 'mat') el.title = empName(res.value);
  updateRowCalc(t, row);
  if (t === 'PROJETS' && f === 'Budget') { const e = document.getElementById('tvTotal'); if (e) e.textContent = 'Total des budgets : ' + fmtNum(DATA().PROJETS.reduce((s, p) => s + (Number(p.Budget) || 0), 0)) + ' FCFA'; }
  if (t === 'EMPLOYES' && f === 'Statut' && res.value === 'Sorti' && !row.DateSortie) toast('Statut « Sorti » : pensez à renseigner DateSortie et MotifSortie.', 'warn', 6000);
  if ((t === 'CONGES' || VALIDATION_TABLES.includes(t) || (t === 'EMPLOYES' && f === 'Statut') || (t === 'CONTRATS' && f === 'Statut')) && ['Statut', 'Validation'].includes(f)) refreshBody(t);
}

/* Identifiants automatiques */
function nextNum(list, key, re) { return list.reduce((m, r) => { const x = re.exec(String(r[key])); return x ? Math.max(m, parseInt(x[1], 10)) : m; }, 0) + 1; }
function nextId(t, row) {
  const d = DATA()[t];
  switch (t) {
    case 'SERVICES': return 'S' + pad(nextNum(d, 'ServiceID', /^S(\d+)$/), 3);
    case 'FONCTIONS': return 'F' + pad(nextNum(d, 'FonctionID', /^F(\d+)$/), 3);
    case 'PROJETS': return 'PRJ' + pad(nextNum(d, 'ProjetID', /^PRJ(\d+)$/), 3);
    case 'CENTRES_COUTS': return 'CC-DEMO-' + pad(nextNum(d, 'CentreCoutID', /(\d+)$/), 3);
    case 'HIERARCHIE': return 'ORG-' + pad(nextNum(d, 'ID', /^ORG-(\d+)$/), 3);
    case 'REFERENTIEL_PERSONNEL': return nextNum(d, 'N°', /^(\d+)$/);
    case 'CONGES': { const y = (parseDateAny(row.DateDemande) || new Date()).getFullYear(); return `CONG-${y}-${pad(nextNum(d.filter(r => String(r.DemandeID).startsWith(`CONG-${y}-`)), 'DemandeID', /-(\d+)$/), 4)}`; }
    case 'HEURES_SUP': { const y = (parseDateAny(row.Date) || new Date()).getFullYear(); return `HS-${y}-${pad(nextNum(d.filter(r => String(r.ID).startsWith(`HS-${y}-`)), 'ID', /-(\d+)$/), 4)}`; }
    case 'CONTRATS': { const base = 'CTR-' + row.Matricule; let id = base, n = 2; while (d.some(r => r.ContratID === id)) id = base + '-' + (n++); return id; }
    default: return '';
  }
}
function blankRow(t) {
  const r = { _id: 0 };
  FIELDS[t].forEach(f => { if (!f.calc) r[f.k] = ''; });
  return r;
}
function newDraft(t) {
  const r = blankRow(t), pi = periodInfo(), today = todayISO();
  if (t === 'EMPLOYES') Object.assign(r, { Sexe: 'M', DateEmbauche: today, Statut: 'Actif', TypeTravailleur: (ERP_DB.REGIMES[0] || {}).Type || '', RegimeSocial: 'CNSS TOGO', Origine: 'Saisie manuelle', Banque: '' });
  if (t === 'CONTRATS') Object.assign(r, { Statut: 'En préparation', DateAlerteJours: 30, LieuTravail: 'Lomé — siège', DateSignature: today });
  if (t === 'CONGES') Object.assign(r, { TypeConge: 'Congé annuel', DateDemande: today, Statut: 'En attente', Validateur: 'À valider' });
  if (t === 'PRESENCES') Object.assign(r, { Mois: pi.mois, Annee: pi.annee, Presence: 30, JoursAbsence: 0, JoursConge: 0, Validation: 'En attente', Commentaire: '' });
  if (t === 'MISSIONS') Object.assign(r, { Mois: pi.mois, Annee: pi.annee, Validation: 'En attente', DateDebut: today, DateFin: today });
  if (t === 'HEURES_SUP') Object.assign(r, { Date: today, Coefficient: Number(param('TauxHeureSupplementaire')) || 1.15, Validation: 'En attente', Heures: '' });
  return r;
}
function addInline(t) {
  if (!canEdit(t)) return toast('Droit insuffisant (lecture seule).', 'bad');
  const r = blankRow(t);
  r._id = UID++;
  r[TBL[t].key] = nextId(t, r);
  if (t === 'SERVICES') r.Famille = 'Production';
  if (t === 'FONCTIONS') r.SalaireIndicatif = 0;
  if (t === 'PROJETS') r.Budget = 0;
  if (t === 'CENTRES_COUTS') r.Actif = 'Oui';
  if (t === 'HIERARCHIE') r['Statut de rattachement'] = 'À confirmer';
  DATA()[t].push(r);
  audit('Création', t, rowKey(t, r), '', 'Nouvelle ligne', '');
  saveDB();
  const st = tvState(t); st.q = ''; st.f = {}; st.page = 1e6;
  renderView();
  toast('Ligne ajoutée à la fin du tableau — complétez les champs jaunes.', 'ok');
  const last = document.querySelector('#tvBody tbody tr:last-child input.in, #tvBody tbody tr:last-child select.in');
  if (last) { last.scrollIntoView({ block: 'center' }); }
}
async function deleteRow(t, id) {
  if (!canEdit(t)) return toast('Droit insuffisant (lecture seule).', 'bad');
  const d = DATA()[t], row = d.find(r => r._id === Number(id));
  if (!row) return;
  let warn = '';
  const blocked = (t === 'SERVICES' || t === 'PROJETS') ? refCount(t, row, TBL[t].key) : (t === 'FONCTIONS' ? refCount(t, row, 'Libelle') : 0);
  if (blocked > 0) return toast(`Suppression impossible : cette valeur est utilisée par ${blocked} ligne(s).`, 'bad', 6000);
  if (t === 'EMPLOYES') {
    const n = DATA().CONTRATS.filter(c => c.Matricule === row.Matricule).length + DATA().CONGES.filter(c => c.Matricule === row.Matricule).length + DATA().PRESENCES.filter(c => c.Matricule === row.Matricule).length;
    warn = `<br><br><strong>Attention :</strong> ${n} contrat(s), congé(s) ou présence(s) restent rattachés à ce matricule. Il est préférable de passer le statut à « Sorti ».`;
  }
  const ok = await confirmModal('Supprimer la ligne', `Supprimer définitivement <strong>${esc(rowKey(t, row))}</strong> de ${esc(t)} ?${warn}`, 'Supprimer', 'btn-red');
  if (!ok) return;
  d.splice(d.indexOf(row), 1);
  audit('Suppression de ligne', t, rowKey(t, row), JSON.stringify(row), '', '');
  saveDB();
  refreshBody(t);
  toast('Ligne supprimée.', 'ok');
}
/* Approbation / refus d'une demande ou validation d'une saisie */
function setDecision(t, id, approve) {
  if (!canEdit(t)) return toast('Droit insuffisant (lecture seule).', 'bad');
  const row = DATA()[t].find(r => r._id === Number(id));
  if (!row) return;
  const who = SESSION ? SESSION.login : 'système';
  if (t === 'CONGES') {
    const old = row.Statut;
    row.Statut = approve ? 'Approuvé' : 'Refusé';
    row.Validateur = who;
    row.DateValidation = todayISO();
    audit(approve ? 'Approbation' : 'Refus', t, row.DemandeID, old, row.Statut, `Validateur ${who} — ${empName(row.Matricule)}`);
  } else {
    const old = row.Validation;
    row.Validation = approve ? 'Validé' : 'Refusé';
    audit(approve ? 'Validation' : 'Refus', t, rowKey(t, row), old, row.Validation, `Validateur ${who}`);
  }
  saveDB();
  refreshBody(t);
  toast(t === 'CONGES' ? `Demande ${row.DemandeID} ${approve ? 'approuvée' : 'refusée'} par ${who}.` : `Ligne ${approve ? 'validée' : 'refusée'}.`, approve ? 'ok' : 'warn');
}
async function validateAllPresences() {
  if (!canEdit('PRESENCES')) return toast('Droit insuffisant (lecture seule).', 'bad');
  const rows = filteredRows('PRESENCES').filter(r => r.Validation === 'En attente');
  if (!rows.length) return toast('Aucune ligne en attente dans la sélection affichée.', 'info');
  const st = tvState('PRESENCES');
  const ok = await confirmModal('Valider tout', `Valider <strong>${rows.length}</strong> ligne(s) de présence en attente (mois ${esc(st.f.Mois || 'tous')} / année ${esc(st.f.Annee || 'toutes')}) ?`, 'Valider tout', 'btn-green');
  if (!ok) return;
  rows.forEach(r => { r.Validation = 'Validé'; });
  audit('Validation en lot', 'PRESENCES', `${st.f.Mois || '*'}/${st.f.Annee || '*'}`, 'En attente', 'Validé', `${rows.length} ligne(s) validée(s)`);
  saveDB();
  refreshBody('PRESENCES');
  toast(`${rows.length} ligne(s) de présence validée(s).`, 'ok');
}

/* ==========================================================================
   SECTION 23 — FORMULAIRE MODAL (création, modification, consultation)
   ========================================================================== */
let MODAL = null;
const mfInput = (f, v, ro) => {
  const a = `data-mf="${esc(f.k)}"`, dis = ro ? ' disabled' : '';
  if (f.kind === 'list') {
    let list = f.opts();
    if (v !== '' && v != null && !list.includes(v)) list = list.concat([v]);
    return `<select class="in" ${a}${dis}><option value=""></option>${list.map(x => `<option value="${esc(x)}"${x === v ? ' selected' : ''}>${esc(x)}</option>`).join('')}</select>`;
  }
  if (f.kind === 'date') return `<input type="date" class="in" ${a} value="${esc(v || '')}"${dis}>`;
  if (f.kind === 'mat') return `<input type="text" class="in" ${a} value="${esc(v)}" list="dlMat"${dis} autocomplete="off">`;
  const num = f.kind === 'int' || f.kind === 'dec';
  return `<input type="text" class="in${num ? ' num' : ''}" ${a} value="${esc(v === '' || v == null ? '' : (num ? String(v).replace('.', ',') : v))}"${dis} autocomplete="off">`;
};
function previewMatricule(d) {
  const pop = populationOf(d) || 'Interne';
  return nextMatricule(pop, d.DateEmbauche || todayISO()).matricule;
}
function modalCalcValues() {
  const { t, draft, creating } = MODAL;
  const probe = Object.assign({}, draft);
  if (t === 'EMPLOYES' && creating) probe.Matricule = previewMatricule(draft);
  const c = calcRow(t, probe);
  if (t === 'EMPLOYES' && creating) c.Matricule = probe.Matricule;
  if (t === 'CONTRATS' && creating) c.ContratID = draft.Matricule ? nextId('CONTRATS', draft) : '';
  if (t === 'CONGES' && creating) c.DemandeID = nextId('CONGES', draft);
  if (t === 'HEURES_SUP' && creating) c.ID = nextId('HEURES_SUP', draft);
  return c;
}
function modalHtml() {
  const { t, draft, creating, ed } = MODAL;
  const c = modalCalcValues();
  const title = creating ? meta_title(t) : `${ed ? 'Modifier' : 'Consulter'} — ${esc(rowKey(t, draft))}`;
  const fields = FIELDS[t].map(f => {
    let ctlHtml;
    if (f.calc || (f.ro && creating)) ctlHtml = `<span class="calc-field" data-mcalc="${esc(f.k)}">${f.calc ? calcDisplay(t, f.k, c[f.k]) : esc(c[f.k] || (f.ro ? 'généré à l\'enregistrement' : ''))}</span>`;
    else if (f.ro) ctlHtml = `<span class="calc-field">${esc(draft[f.k])}</span>`;
    else ctlHtml = mfInput(f, draft[f.k], !ed);
    return `<div class="mf ${f.calc || f.ro ? 'mf-calc' : ''}"><label>${esc(f.k)}${f.req ? ' <b class="req">*</b>' : ''}${f.calc ? ' <i>(calculé)</i>' : ''}</label>${ctlHtml}</div>`;
  }).join('');
  return `<div class="modal-back" data-mback="1"><div class="modal modal-wide ${ed ? '' : 'readonly-mode'}" role="dialog" aria-modal="true">
    <div class="m-head">${title}</div>
    <div class="m-body"><div class="m-err hidden" id="mErr"></div><div class="mform">${fields}</div>
    <p class="foot-note">Champs jaunes : saisie · champs gris : calculés ou générés automatiquement · <b class="req">*</b> obligatoire.</p></div>
    <div class="m-foot"><button class="btn btn-grey" data-mact="cancel">${ed ? 'Annuler' : 'Fermer'}</button>${ed ? '<button class="btn btn-green" data-mact="save">💾 Enregistrer</button>' : ''}</div></div></div>`;
}
const meta_title = t => ({ EMPLOYES: 'Nouveau dossier du personnel', CONTRATS: 'Nouveau contrat', CONGES: 'Nouvelle demande de congé', PRESENCES: 'Nouvelle exception de présence', MISSIONS: 'Nouvelle mission', HEURES_SUP: 'Nouvelle saisie d\'heures supplémentaires' }[t] || 'Nouvelle ligne');

function openRecordModal(t, id) {
  const creating = id == null;
  const row = creating ? newDraft(t) : clone(DATA()[t].find(r => r._id === Number(id)));
  MODAL = { t, id: creating ? null : Number(id), creating, draft: row, ed: canEdit(t) };
  const zone = document.getElementById('modal-zone');
  zone.onclick = null;
  zone.innerHTML = modalHtml();
  const first = zone.querySelector('[data-mf]:not([disabled])');
  if (first) first.focus();
}
function closeModal() { MODAL = null; document.getElementById('modal-zone').innerHTML = ''; }
function setMF(k, v) {
  const el = document.querySelector(`#modal-zone [data-mf="${CSS.escape(k)}"]`);
  if (el) el.value = v === '' || v == null ? '' : String(v).replace(/^(\d+)\.(\d+)$/, (m, a, b) => (field(MODAL.t, k) && field(MODAL.t, k).kind === 'dec') ? `${a},${b}` : m);
}
/* Mise à jour du brouillon à chaque saisie : automatismes puis recalcul des champs gris */
function onModalInput(el) {
  const { t, draft, creating } = MODAL;
  const errBox = document.getElementById('mErr');
  if (errBox) errBox.classList.add('hidden');
  const f = field(t, el.dataset.mf);
  if (!f) return;
  let v = el.value;
  if (f.kind === 'int' || f.kind === 'dec') { const n = parseNum(v); v = v.trim() === '' ? '' : (isNaN(n) ? v : n); }
  draft[f.k] = v;
  if (creating || t === 'CONTRATS') {
    if (t === 'EMPLOYES' && f.k === 'TypeTravailleur') {
      draft.RegimeSocial = populationOf(draft) === 'Externe' ? 'AUCUN' : 'CNSS TOGO'; setMF('RegimeSocial', draft.RegimeSocial);
    }
    if (t === 'CONTRATS' && f.k === 'Matricule' && ctx().emp.has(v)) {
      const e = ctx().emp.get(v);
      Object.assign(draft, { TypeContrat: e.TypeTravailleur, Poste: e.Poste, SalaireBrutMensuel: e.SalaireBase, DateDebut: draft.DateDebut || e.DateEmbauche });
      ['TypeContrat', 'Poste', 'SalaireBrutMensuel', 'DateDebut'].forEach(k => setMF(k, draft[k]));
    }
    if (t === 'MISSIONS' && f.k === 'DateFin' && v) {
      const d = parseDateAny(v); if (d) { draft.Mois = d.getMonth() + 1; draft.Annee = d.getFullYear(); setMF('Mois', draft.Mois); setMF('Annee', draft.Annee); }
    }
    if (t === 'CONGES' && f.k === 'DateDebut' && v && !draft.DateFin) { draft.DateFin = v; setMF('DateFin', v); }
  }
  const c = modalCalcValues();
  document.querySelectorAll('#modal-zone [data-mcalc]').forEach(s => {
    const k = s.dataset.mcalc, fd = field(t, k);
    s.innerHTML = fd && fd.calc ? calcDisplay(t, k, c[k]) : esc(c[k] || '');
  });
}
function saveModal() {
  const { t, draft, creating } = MODAL;
  const errs = [];
  FIELDS[t].forEach(f => {
    if (f.calc || f.ro) return;
    const v = draft[f.k];
    const e = validateCell(t, creating ? draft : Object.assign({}, draft, { _id: MODAL.id }), f, v);
    if (e) errs.push(`${f.k} : ${e}`);
  });
  if (t === 'EMPLOYES' && draft.Statut === 'Sorti' && !draft.DateSortie) errs.push('DateSortie : obligatoire pour le statut « Sorti ».');
  if (t === 'CONTRATS' && draft.Statut !== 'Terminé' && draft.TypeContrat && !ctx().reg.has(draft.TypeContrat)) errs.push('TypeContrat : régime inconnu.');
  if (errs.length) {
    const box = document.getElementById('mErr');
    box.classList.remove('hidden');
    box.innerHTML = '<strong>À corriger :</strong><ul>' + errs.map(e => `<li>${esc(e)}</li>`).join('') + '</ul>';
    return;
  }
  const d = DATA()[t];
  if (creating) {
    const r = Object.assign({}, draft, { _id: UID++ });
    if (t === 'EMPLOYES') { const pop = populationOf(r) || 'Interne'; r.Matricule = nextMatricule(pop, r.DateEmbauche).matricule; }
    if (t === 'CONTRATS') r.ContratID = nextId('CONTRATS', r);
    if (t === 'CONGES') r.DemandeID = nextId('CONGES', r);
    if (t === 'HEURES_SUP') { r.ID = nextId('HEURES_SUP', r); const x = calcHeuresSup(r); r.Mois = x.Mois; r.Annee = x.Annee; }
    d.push(r);
    audit('Création', t, rowKey(t, r), '', JSON.stringify(Object.keys(r).filter(k => k !== '_id' && r[k] !== '').reduce((o, k) => { o[k] = r[k]; return o; }, {})), '');
    toast(t === 'EMPLOYES' ? `Dossier créé — matricule ${r.Matricule}` : 'Ligne créée.', 'ok');
  } else {
    const row = d.find(r => r._id === MODAL.id);
    FIELDS[t].forEach(f => {
      if (f.calc || f.ro) return;
      if (row[f.k] !== draft[f.k]) { audit('Modification', t, rowKey(t, row), row[f.k], draft[f.k], f.k); row[f.k] = draft[f.k]; }
    });
    toast('Modifications enregistrées.', 'ok');
  }
  saveDB();
  closeModal();
  if (hasDOM) { refreshBody(t); renderHeader(); }
}

/* ==========================================================================
   SECTION 24 — ACCUEIL : COMPTEURS RÉELS CALCULÉS À PARTIR DES DONNÉES
   ========================================================================== */
function liveKpis() {
  const kpi = clone(ERP_DB.accueil.kpi);
  const d = DATA();
  if (d.EMPLOYES.length) {
    const actifs = d.EMPLOYES.filter(e => e.Statut === 'Actif');
    const externes = actifs.filter(e => populationOf(e) === 'Externe').length;
    kpi[0].value = actifs.length;                                              // EFFECTIF ACTIF : Statut = Actif
    kpi[0].sub = `sur ${d.EMPLOYES.length} dossiers (dont ${externes} externes)`;
  }
  if (d.CONTRATS.length) kpi[4].value = d.CONTRATS.filter(c => calcContrat(c).Alerte === 'À RENOUVELER').length;   // CONTRATS À RENOUVELER
  kpi[5].value = d.CONGES.filter(c => c.Statut === 'En attente').length;                                           // CONGÉS EN ATTENTE
  return kpi;
}

/* ==========================================================================
   SECTION 25 — IMPORT EXCEL DES 12 FEUILLES (correspondance par nom de colonne)
   ========================================================================== */
function castCell(f, val) {
  if (val === '' || val == null) return '';
  if (f.kind === 'int' || f.kind === 'dec') { const n = typeof val === 'number' ? val : parseNum(val); return isNaN(n) ? '' : n; }
  if (f.kind === 'date') return /^\d{4}-\d{2}-\d{2}/.test(String(val)) ? String(val).slice(0, 10) : '';
  return String(val);
}
/* Lit une feuille : l'en-tête est repéré par ses noms de colonnes, les champs calculés sont ignorés puis recalculés */
function parseTableSheet(aoa, t, db) {
  const cols = INPUT_COLS(t);
  const flds = cols.map(k => field(t, k));
  const h = findRow(aoa, r => r.includes(cols[0]) && cols.filter(c => r.includes(c)).length >= Math.min(3, cols.length), 15);
  if (h < 0) return false;
  const hdr = aoa[h].map(x => (typeof x === 'string' ? x.trim() : x));
  const idx = cols.map(c => hdr.indexOf(c));
  const rows = [];
  let blanks = 0;
  for (let r = h + 1; r < aoa.length; r++) {
    const key = aoa[r][idx[0]];
    if (key === '' || key == null) { if (++blanks > 10) break; continue; }
    blanks = 0;
    const o = { _id: 0 };
    flds.forEach((f, i) => { o[f.k] = idx[i] >= 0 ? castCell(f, aoa[r][idx[i]]) : ''; });
    rows.push(o);
  }
  db.data[t] = rows;
  return true;
}
/* Anciennes sauvegardes : les feuilles importées à l'étape 1 (tableaux génériques) sont converties */
function migrateData(db) {
  TABLE_NAMES.forEach(n => {
    const r = db.raw && db.raw[n];
    if (r && r.layout === 'table' && parseTableSheet([r.headers].concat(r.rows), n, db)) delete db.raw[n];
  });
  ensureIds(db);
}

/* ==========================================================================
   SECTION 26 — ÉVÉNEMENTS DES TABLEAUX ET DES FORMULAIRES
   ========================================================================== */
function bindEvents2() {
  document.addEventListener('change', e => {
    const el = e.target;
    if (!el.dataset) return;
    if (el.dataset.tf !== undefined) {
      const st = tvState(el.dataset.t);
      st.f[el.dataset.tf] = el.value; st.page = 0;
      refreshBody(el.dataset.t);
      return;
    }
    if (el.dataset.t && el.matches('input.in, select.in')) { onTableChange(el); return; }
    if (MODAL && el.dataset.mf && el.tagName === 'SELECT') onModalInput(el);
  });
  document.addEventListener('input', e => {
    const el = e.target;
    if (!el.dataset) return;
    if (el.dataset.tsearch) {
      const st = tvState(el.dataset.tsearch);
      st.q = el.value; st.page = 0;
      refreshBody(el.dataset.tsearch);
      return;
    }
    if (MODAL && el.dataset.mf) onModalInput(el);
  });
  document.addEventListener('click', e => {
    const m = e.target.closest('[data-mact]');
    if (m && MODAL) { if (m.dataset.mact === 'save') saveModal(); else closeModal(); return; }
    if (MODAL && e.target.dataset && e.target.dataset.mback) { closeModal(); return; }
    const b = e.target.closest('[data-tact]');
    if (!b) return;
    const d = b.dataset;
    switch (d.tact) {
      case 'page': { const st = tvState(d.t); st.page = Math.max(0, st.page + Number(d.d)); refreshBody(d.t); break; }
      case 'add': if (TBL[d.t].modal) openRecordModal(d.t, null); else addInline(d.t); break;
      case 'edit': case 'view': openRecordModal(d.t, Number(d.id)); break;
      case 'del': deleteRow(d.t, d.id); break;
      case 'approve': setDecision(d.t, d.id, true); break;
      case 'reject': setDecision(d.t, d.id, false); break;
      case 'validate-all': validateAllPresences(); break;
      default: break;
    }
  });
  document.addEventListener('keydown', e => {
    if (e.key === 'Escape' && MODAL) { closeModal(); return; }
    if (e.key === 'Enter' && e.target.matches && e.target.matches('input.in[data-t]')) e.target.blur();
  });
}

/* ==========================================================================
   SECTION 19 — ÉVÉNEMENTS ET DÉMARRAGE
   ========================================================================== */
function onClick(e) {
  const go = e.target.closest('[data-go]');
  if (go) { e.preventDefault(); goTo(go.dataset.go); return; }
  const a = e.target.closest('[data-act]');
  if (!a) return;
  const d = a.dataset;
  switch (d.act) {
    case 'login': doLogin(); break;
    case 'logout': doLogout(); break;
    case 'fill-login':
      $('loginSel').value = d.l;
      $('loginCode').value = SEED.pins[d.l] || '';
      $('loginCode').focus();
      break;
    case 'add-row': addRow(d.s); break;
    case 'del-row': delRow(d.s, Number(d.i)); break;
    case 'add-list': addListValue(d.l); break;
    case 'del-list': delListValue(d.l, Number(d.i)); break;
    case 'grid-page': { const st = PAGES[d.g] || (PAGES[d.g] = { q: '', p: 0 }); st.p = Math.max(0, st.p + Number(d.d)); renderView(); break; }
    case 'copy-mat': {
      const g = ERP_DB.GENERATEUR;
      const txt = nextMatricule(g.population, g.dateEntree).matricule;
      if (navigator.clipboard && navigator.clipboard.writeText) navigator.clipboard.writeText(txt).then(() => toast('Matricule copié : ' + txt, 'ok'), () => toast(txt, 'info'));
      else toast(txt, 'info');
      break;
    }
    default: break;
  }
}
function onInput(e) {
  const t = e.target;
  if (t.dataset && t.dataset.act === 'grid-search') {
    const g = t.dataset.g;
    PAGES[g] = { q: t.value, p: 0 };
    renderView();
    const n = document.querySelector(`[data-act="grid-search"][data-g="${CSS.escape(g)}"]`);
    if (n) { n.focus(); n.setSelectionRange(t.value.length, t.value.length); }
  }
  if (t.id === 'hashLogin' || t.id === 'hashCode') $('hashResult').textContent = codeHash($('hashLogin').value, $('hashCode').value);
}
function onKeyDown(e) {
  const t = e.target;
  if (e.key !== 'Enter') return;
  if (t.id === 'loginCode') { e.preventDefault(); doLogin(); }
  else if (t.dataset && t.dataset.newlist) { e.preventDefault(); addListValue(t.dataset.newlist); }
  else if (t.matches && t.matches('input.in[data-s]')) t.blur();
}
function bindEvents() {
  $('btnImport').addEventListener('click', () => $('fileInput').click());
  $('fileInput').addEventListener('change', e => { const f = e.target.files[0]; e.target.value = ''; importFile(f); });
  $('btnJson').addEventListener('click', exportJson);
  $('btnXlsx').addEventListener('click', exportExcel);
  $('btnReset').addEventListener('click', resetDemo);
  document.addEventListener('change', e => { const el = e.target; if (el.dataset && el.dataset.s && el.matches('input.in, select.in')) onFieldChange(el); });
  document.addEventListener('click', onClick);
  document.addEventListener('input', onInput);
  document.addEventListener('keydown', onKeyDown);
  window.addEventListener('hashchange', routeFromHash);
  bindEvents2();
}
function init() {
  ERP_DB = loadDB();
  const firstRun = !ERP_DB;
  if (firstRun) ERP_DB = buildDemoDB();
  restoreSession();
  if (firstRun) { audit('Initialisation', 'ACCUEIL', '', '', 'Données de démonstration', 'Premier chargement du logiciel'); saveDB(); }
  bindEvents();
  routeFromHash();
}
if (hasDOM) {
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
}

/* Exports pour les tests automatisés sous Node (sans effet dans le navigateur) */
if (typeof module !== 'undefined' && module.exports) {
  module.exports = {
    SEED, SEED2, SHEET_ORDER, RUB_SHEETS, TABLE_NAMES, FIELDS, TBL, calcRow, calcEmploye, calcContrat, calcConge, calcHeuresSup, liveKpis, parseTableSheet, editCell, validateCell, nextId, setDecision, datedif, networkdays, ensureIds, filteredRows, tvState, viewTable, blankRow, newDraft, codeHash, buildDemoDB, tryLogin, accesEffectif, periodInfo, nextMatricule, parseInput, applyEdit, editTarget, parseWorkbook, parseGeneric,
    buildExportAOA, levelOf, canEdit, canOpen, setSession, clearSession, matriculeList, PARSERS, sheetHtml, viewHome, statusClass,
    __setDB(db) { ERP_DB = db; CTX = null; }, __getDB() { return ERP_DB; }, __session() { return SESSION; }, __setCurrent(c) { CURRENT = c; }
  };
}
