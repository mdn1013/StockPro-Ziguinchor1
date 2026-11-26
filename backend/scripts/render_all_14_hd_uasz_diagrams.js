const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');

const EDGE_PATH = 'C:\\Program Files (x86)\\Microsoft\\Edge\\Application\\msedge.exe';
const CAPTURES_DIR = 'C:\\Users\\user\\.gemini\\antigravity\\brain\\cb530461-57ab-4f21-a95a-a1bdd799d3dd\\captures';
const TEMP_HTML = path.join(__dirname, 'temp_uasz_hd_diag.html');

if (!fs.existsSync(CAPTURES_DIR)) fs.mkdirSync(CAPTURES_DIR, { recursive: true });

// 14 Diagrammes complets Génie Logiciel & UML (Modèle officiel UASZ)
// Dimensions calibrées au ratio exact de chaque graphe + polices 19-21px GRAS + Retina 2x !
const diagrams = [
  {
    name: 'uasz_diag_01_scrum_kanban.png',
    title: 'Diagramme 01 — Planification Agile Scrum & Flux Kanban en 4 Sprints',
    width: 1220,
    height: 430,
    fontSize: '19px',
    code: `
flowchart LR
    S1["<b>SPRINT 1 (Sem. 1-2)</b><br/>Enquete Ziguinchor<br/>Cahier des Charges<br/>UML & Schema Prisma"] ==> S2["<b>SPRINT 2 (Sem. 3-4)</b><br/>API Express & JWT<br/>RBAC 6 Roles Metiers<br/>Catalogue & Multi-Depots"]
    S2 ==> S3["<b>SPRINT 3 (Sem. 5-6)</b><br/>Caisse Vendeur ACID<br/>Ajout Produit Vendeur<br/>Alertes & Wave / OM"]
    S3 ==> S4["<b>SPRINT 4 (Sem. 7-8)</b><br/>6 Interfaces Dediees<br/>26 Tests Vitest (100%)<br/>Deploiement Cloud"]
    classDef sp fill:#FDF2F6,stroke:#1E3A8A,stroke-width:3px,color:#0F172A;
    class S1,S2,S3,S4 sp;
`,
  },
  {
    name: 'uasz_diag_02_cas_utilisation_global.png',
    title: 'Diagramme 02 — Diagramme Global des Cas d Utilisation UML (6 Acteurs)',
    width: 1180,
    height: 820,
    fontSize: '19px',
    code: `
flowchart LR
    subgraph Acteurs ["Les 6 Acteurs Metiers"]
        direction TB
        A_Admin["<b>Administrateur</b>"]
        A_Gest["<b>Gestionnaire Stock</b>"]
        A_Vend["<b>Vendeur Comptoir</b>"]
        A_Cmd["<b>Gest. Commandes</b>"]
        A_Four["<b>Fournisseur B2B</b>"]
        A_Cli["<b>Client BTP</b>"]
    end

    subgraph Systeme ["Plateforme StockPro Ziguinchor"]
        direction TB
        UC1(["S authentifier & Session JWT"])
        UC2(["Gerer Utilisateurs & Activer Comptes"])
        UC3(["Ajouter & Modifier Produits Catalogue"])
        UC4(["Enregistrer Vente Caisse & Ticket"])
        UC5(["Gerer Entrees, Sorties & Transferts"])
        UC6(["Configurer & Acquitter Alertes"])
        UC7(["Piloter Bons de Commande & PDF"])
        UC8(["Suivre Ses Produits & Ruptures"])
        UC9(["Acheter en Boutique & Avis Clients"])
        UC10(["Regler via Wave / Orange Money / Especes"])
        UC11(["Consulter Rapports & Parametres"])
    end

    A_Admin --> UC1 & UC2 & UC3 & UC5 & UC6 & UC7 & UC11
    A_Gest --> UC1 & UC3 & UC5 & UC6 & UC11
    A_Vend --> UC1 & UC3 & UC4
    A_Cmd --> UC1 & UC6 & UC7
    A_Four --> UC1 & UC8
    A_Cli --> UC1 & UC9

    UC4 -.->|include| UC10
    UC9 -.->|include| UC10
    UC7 -.->|include| UC10

    classDef actor fill:#EFF6FF,stroke:#1D4ED8,stroke-width:3px,color:#1E3A8A;
    classDef uc fill:#FDF2F6,stroke:#C96C8E,stroke-width:2.5px,color:#0F172A;
    class A_Admin,A_Gest,A_Vend,A_Cmd,A_Four,A_Cli actor;
    class UC1,UC2,UC3,UC4,UC5,UC6,UC7,UC8,UC9,UC10,UC11 uc;
`,
  },
  {
    name: 'uasz_diag_03_uc_vendeur_detail.png',
    title: 'Diagramme 03 — Cas d Utilisation Detaille : Espace Vendeur Comptoir',
    width: 1180,
    height: 580,
    fontSize: '20px',
    code: `
flowchart LR
    V["<b>Vendeur Comptoir</b><br/>(vendeur@stockpro.sn)"]

    subgraph EspVend ["Perimetre Autorise Espace Vendeur (RBAC)"]
        U_Cat(["Consulter Disponibilite Multi-Depots"])
        U_Add(["<b>Ajouter un Nouveau Produit (+ Catalogue)</b>"])
        U_Mod(["Modifier Fiche / Photo / QR Rayon"])
        U_Sale(["Enregistrer Vente Caisse Comptoir"])
        U_Pay(["Encaisser Wave / Orange Money / Especes"])
        U_Rec(["Imprimer Recu Officiel REC-XXXX"])
        U_Avis(["Repondre aux Avis Clients"])
    end

    V ==> U_Cat & U_Add & U_Mod & U_Sale & U_Avis
    U_Sale -.->|include| U_Pay
    U_Sale -.->|include| U_Rec

    classDef vend fill:#DDF4E8,stroke:#15803D,stroke-width:3px,color:#14532D;
    classDef ucV fill:#FFFCFD,stroke:#15803D,stroke-width:2.5px,color:#0F172A;
    class V vend;
    class U_Cat,U_Add,U_Mod,U_Sale,U_Pay,U_Rec,U_Avis ucV;
`,
  },
  {
    name: 'uasz_diag_04_seq_inscription_admin.png',
    title: 'Diagramme 04 — Sequence UML : Inscription & Validation par l Administrateur',
    width: 1180,
    height: 680,
    fontSize: '18px',
    code: `
sequenceDiagram
    autonumber
    actor Cand as Candidat
    participant UI as Portail /login
    participant API as API Auth & Users
    actor Admin as Administrateur
    participant DB as Base Prisma

    Cand->>UI: Remplit formulaire inscription (Nom, Email, Role)
    UI->>API: POST /api/auth/register
    API->>DB: Hasher Bcrypt (10 tours) & INSERT User (actif = false)
    DB-->>API: Compte cree verrouille
    API-->>UI: HTTP 201 ("Compte en attente de validation Admin")
    Note over Cand,API: Toute connexion renvoie HTTP 403 tant que actif = false
    Admin->>API: PUT /api/utilisateurs/:id (actif = true)
    API->>DB: UPDATE User SET actif = true
    DB-->>API: Compte active en base
    API-->>Admin: Confirmation d activation immediate
`,
  },
  {
    name: 'uasz_diag_05_seq_ajout_produit_vendeur.png',
    title: 'Diagramme 05 — Sequence UML : Ajout d un Produit par le Vendeur Comptoir',
    width: 1200,
    height: 720,
    fontSize: '18px',
    code: `
sequenceDiagram
    autonumber
    actor Vend as Vendeur Comptoir
    participant Form as Modale ProduitForm
    participant Auth as Garde JWT & RBAC
    participant Ctrl as POST /api/produits
    participant DB as Base Prisma

    Vend->>Form: Clique "+ Nouveau Produit" & saisit Nom, Prix, Seuil, Photo
    Form->>Auth: POST /api/produits (Bearer JWT VENDEUR)
    Auth->>Auth: Verifier role dans [ADMIN, GESTIONNAIRE, VENDEUR]
    alt Role non autorise (Client USER ou FOURNISSEUR)
        Auth-->>Form: HTTP 403 Forbidden ("Acces refuse")
    else Role autorise (VENDEUR, GESTIONNAIRE ou ADMIN)
        Auth->>Ctrl: Requete validee par Schema Zod
        Ctrl->>DB: Generer/Verifier Code EAN (604XXXXXXXXX)
        Ctrl->>DB: INSERT INTO Produit (nom, prixAchat, prixVente, stockMin)
        Ctrl->>DB: Initialiser StockDepot sur les 3 depots actifs
        DB-->>Ctrl: Produit enregistre
        Ctrl-->>Form: HTTP 201 Created (Nouveau Produit)
        Form-->>Vend: Notification Succes & Mise a jour Catalogue
    end
`,
  },
  {
    name: 'uasz_diag_06_seq_vente_caisse.png',
    title: 'Diagramme 06 — Sequence UML : Vente Comptoir ACID & Detection d Alerte',
    width: 1200,
    height: 760,
    fontSize: '18px',
    code: `
sequenceDiagram
    autonumber
    actor V as Vendeur Comptoir
    participant UI as Interface Caisse
    participant API as Controleur Mouvements
    participant Alert as AlerteService
    participant DB as Base Prisma ACID

    V->>UI: Selectionne Article, Quantite & Mode (Wave / OM / Especes)
    UI->>API: POST /api/mouvements (Bearer JWT VENDEUR)
    activate API
    API->>DB: Lire StockDepot (produitId, depotId)
    DB-->>API: Quantite disponible (ex: 25 sacs)
    alt Quantite demandee > Stock disponible
        API-->>UI: HTTP 400 Bad Request ("Stock insuffisant - Rollback")
        UI-->>V: Message d erreur visuel : Vente bloquee
    else Stock suffisant
        Note over API,DB: Transaction Atomique prisma.$transaction
        API->>DB: UPDATE StockDepot SET quantite = quantite - qte
        API->>DB: INSERT Mouvement (SORTIE, Recu REC-XXXX)
        DB-->>API: Commit SQL confirme
        API->>Alert: Verifier si nouveauStock <= stockMin
        Alert->>DB: Creer Alerte Critique si seuil franchi
        API-->>UI: HTTP 201 Created + Ticket Recu
        deactivate API
        UI-->>V: Affichage Ticket Imprimable & Stock mis a jour
    end
`,
  },
  {
    name: 'uasz_diag_07_activites_metier.png',
    title: 'Diagramme 07 — Diagramme d Activites UML : Flux Vente, Stock & Alerte',
    width: 980,
    height: 880,
    fontSize: '18px',
    code: `
flowchart TD
    Start(("<b>DEBUT</b>")) ==> A1["<b>Selectionner l article au comptoir</b><br/>ou cliquer sur + Nouveau Produit"]
    A1 ==> D1{"<b>Deja au<br/>catalogue ?</b>"}
    D1 -- "Non" ==> A2["<b>Creer fiche Produit</b><br/>& Code-Barres EAN 604"]
    A2 ==> A3["<b>Verifier stock du depot</b>"]
    D1 -- "Oui" ==> A3
    A3 ==> D2{"<b>Stock >=<br/>Quantite ?</b>"}
    D2 -- "Non" ==> E1["<b>Bloquer la vente (HTTP 400)</b><br/>Signaler Rupture au Gestionnaire"]
    E1 ==> Stop1(("<b>FIN ECHEC</b>"))
    D2 -- "Oui" ==> A4["<b>Encaisser client</b><br/>(Wave / Orange Money / Especes)"]
    A4 ==> A5["<b>Transaction ACID :</b><br/>Deduire StockDepot + Creer Mouvement"]
    A5 ==> A6["<b>Editer Recu REC-YYYYMMDD</b>"]
    A6 ==> D3{"<b>Stock <=<br/>Seuil Min ?</b>"}
    D3 -- "Oui" ==> A7["<b>Declencher Alerte Critique</b><br/>& Suggerer Commande Fournisseur"]
    D3 -- "Non" ==> Stop2(("<b>FIN SUCCES</b>"))
    A7 ==> Stop2

    classDef step fill:#FFFCFD,stroke:#1E3A8A,stroke-width:2.5px,color:#0F172A;
    classDef dec fill:#FDF2F6,stroke:#C96C8E,stroke-width:2.5px,color:#0F172A;
    classDef ok fill:#DDF4E8,stroke:#15803D,stroke-width:3px,color:#14532D;
    classDef err fill:#FEE2E2,stroke:#DC2626,stroke-width:2.5px,color:#991B1B;
    class A1,A2,A3,A4,A5,A6 step;
    class D1,D2,D3 dec;
    class Start,Stop2 ok;
    class E1,Stop1,A7 err;
`,
  },
  {
    name: 'uasz_diag_08_etats_transitions.png',
    title: 'Diagramme 08 — Diagramme d Etats-Transitions UML : Bon de Commande',
    width: 1220,
    height: 460,
    fontSize: '19px',
    code: `
stateDiagram-v2
    direction LR
    [*] --> BROUILLON : Creation
    BROUILLON --> EN_ATTENTE : Soumission
    BROUILLON --> ANNULE : Abandon
    EN_ATTENTE --> VALIDE : Validation
    VALIDE --> EN_PREPARATION : Preparation
    EN_PREPARATION --> RECU : Reception (+Stock)
    RECU --> SOLDE : Paiement Wave/OM
    RECU --> LITIGE : Ecart constate
    LITIGE --> SOLDE : Resolution
    SOLDE --> [*] : Archivage
    ANNULE --> [*]
`,
  },
  {
    name: 'uasz_diag_09_architecture_3tiers.png',
    title: 'Diagramme 09 — Architecture Logicielle 3-Tiers & Chaine de Securite RBAC',
    width: 1220,
    height: 480,
    fontSize: '19px',
    code: `
flowchart LR
    subgraph T1 ["TIER 1 : PRESENTATION"]
        UI["<b>React 18 + TypeScript</b><br/>6 Espaces Metiers Dedies<br/>TanStack Query & Vite 5"]
    end

    subgraph T2 ["TIER 2 : METIER & SECURITE"]
        MW["<b>Pipeline Securite Express</b><br/>Helmet -> CORS -> JWT<br/>requireRole(6) -> Zod"]
        SVC["<b>Services Metiers</b><br/>Mouvements ACID, Alertes<br/>Wave/OM, PDFKit, ExcelJS"]
        MW ==> SVC
    end

    subgraph T3 ["TIER 3 : PERSISTANCE"]
        ORM["<b>Prisma Client ORM</b><br/>Transactions $transaction"]
        SGBD[("<b>Base Relationnelle</b><br/>SQLite 3 / PostgreSQL")]
        ORM <==> SGBD
    end

    UI <==>|"HTTPS / JSON"| MW
    SVC <==>|"Requetes Typees"| ORM

    classDef c1 fill:#FDF2F6,stroke:#C96C8E,stroke-width:3px,color:#0F172A;
    classDef c2 fill:#EFF6FF,stroke:#1D4ED8,stroke-width:3px,color:#1E3A8A;
    classDef c3 fill:#DDF4E8,stroke:#15803D,stroke-width:3px,color:#14532D;
    class UI c1;
    class MW,SVC c2;
    class ORM,SGBD c3;
`,
  },
  {
    name: 'uasz_diag_10_composants.png',
    title: 'Diagramme 10 — Diagramme de Composants UML (Modulaire Full-Stack)',
    width: 1180,
    height: 740,
    fontSize: '18px',
    code: `
flowchart TD
    subgraph ClientSPA ["Couche Presentation : Composants React 18 (SPA)"]
        C_Auth["<b>AuthProvider & ProtectedRoute</b><br/>(6 Espaces Metiers)"]
        C_Dash["<b>6 Dashboards Specialises</b><br/>(Admin, Gest, Vendeur, Cmd, Fourn, Client)"]
        C_AlertUI["<b>Centre des Alertes Premium</b><br/>& Modale ProduitForm"]
        C_ApiSvc["<b>Client HTTP Axios + JWT</b><br/>& Cache TanStack Query v5"]
    end

    subgraph ServerAPI ["Couche Applicative : Serveur Unifie Node.js / Express"]
        M_Sec["<b>Middlewares Securite</b><br/>Helmet, CORS, JWT, requireRole, Zod"]
        R_Core["<b>Controleurs REST</b><br/>Auth, Produits, Mouvements, Depots, Commandes"]
        S_Alert["<b>AlerteService & Cron</b><br/>(Seuils & Peremptions)"]
        S_Wave["<b>WaveService & Exports</b><br/>PDFKit / ExcelJS / QRCode"]
        Swag["<b>Swagger OpenAPI 3.0</b><br/>(/api-docs)"]
    end

    subgraph DataLayer ["Couche Persistance & Operateurs Externes"]
        ORM["<b>Prisma Client ORM</b><br/>(Transactions ACID)"]
        DB[("<b>SGBD Relationnel</b><br/>SQLite 3 / PostgreSQL")]
        Ext["<b>Passerelles Mobile Money</b><br/>Wave, Orange Money & SMS"]
    end

    C_Auth & C_Dash & C_AlertUI ==> C_ApiSvc
    C_ApiSvc <==>|"JSON / HTTPS"| M_Sec
    M_Sec ==> R_Core
    R_Core ==> S_Alert & S_Wave & ORM
    S_Alert ==> ORM
    ORM <==> DB
    S_Wave ==> Ext

    classDef ui fill:#FDF2F6,stroke:#C96C8E,stroke-width:2.5px,color:#0F172A;
    classDef api fill:#EFF6FF,stroke:#1D4ED8,stroke-width:2.5px,color:#1E3A8A;
    classDef db fill:#DDF4E8,stroke:#15803D,stroke-width:2.5px,color:#14532D;
    class C_Auth,C_Dash,C_AlertUI,C_ApiSvc ui;
    class M_Sec,R_Core,S_Alert,S_Wave,Swag api;
    class ORM,DB,Ext db;
`,
  },
  {
    name: 'uasz_diag_11_packages.png',
    title: 'Diagramme 11 — Diagramme de Packages UML (Organisation du Code)',
    width: 1180,
    height: 620,
    fontSize: '19px',
    code: `
flowchart LR
    subgraph PKG_FRONT ["Package frontend/src"]
        direction TB
        P_Pages["<b>pages/</b><br/>Dashboard, Alertes, Produits,<br/>Ventes, Stock, Transferts,<br/>Commandes, Utilisateurs..."]
        P_Comp["<b>components/</b><br/>Sidebar, Navbar, Layout,<br/>WaveModal, QRCodeModal"]
        P_Hooks["<b>hooks/</b><br/>useAuth.tsx, useAlerts.ts"]
        P_Services["<b>services/ & types/</b><br/>api.ts, index.ts"]
        P_Pages ==> P_Comp & P_Hooks & P_Services
        P_Comp ==> P_Hooks
        P_Hooks ==> P_Services
    end

    subgraph PKG_BACK ["Package backend/src"]
        direction TB
        B_Routes["<b>routes/</b><br/>auth, produits, mouvements,<br/>alertes, commandes, rapports,<br/>utilisateurs, avis, litiges"]
        B_Mid["<b>middlewares/</b><br/>auth.ts, errorHandler.ts, upload.ts"]
        B_Svc["<b>services/</b><br/>alerteService, waveService, pdfService"]
        B_Cfg["<b>config/ & prisma/</b><br/>prisma.ts, schema.prisma"]
        B_Tests["<b>tests/ (26/26)</b><br/>unit/ & integration/ Vitest"]
        B_Routes ==> B_Mid & B_Svc & B_Cfg
        B_Svc ==> B_Cfg
        B_Tests ==> B_Routes & B_Svc
    end

    P_Services -.->|"Appels REST /api/*"| B_Routes

    classDef pf fill:#F5F3FF,stroke:#7C3AED,stroke-width:2.5px,color:#0F172A;
    classDef pb fill:#EFF6FF,stroke:#1D4ED8,stroke-width:2.5px,color:#1E3A8A;
    class P_Pages,P_Comp,P_Hooks,P_Services pf;
    class B_Routes,B_Mid,B_Svc,B_Cfg,B_Tests pb;
`,
  },
  {
    name: 'uasz_diag_12_classes.png',
    title: 'Diagramme 12 — Diagramme de Classes UML Conceptuel (11 Entites)',
    width: 1280,
    height: 860,
    fontSize: '18px',
    code: `
classDiagram
    class User {
        +String id
        +String prenom
        +String nom
        +String email
        +Role role
        +Boolean actif
    }
    class Produit {
        +String id
        +String nom
        +String codeBarres
        +Float prixAchat
        +Float prixVente
        +Int stockMin
        +DateTime datePeremption
    }
    class Famille {
        +String id
        +String nom
    }
    class Depot {
        +String id
        +String nom
        +String adresse
    }
    class StockDepot {
        +String id
        +Int quantite
    }
    class Mouvement {
        +String id
        +TypeMouvement type
        +Int quantite
        +String motif
    }
    class Fournisseur {
        +String id
        +String nom
        +String telephone
    }
    class BonCommande {
        +String id
        +String numero
        +StatutCommande statut
        +Float montantTotal
    }
    class LigneCommande {
        +String id
        +Int quantite
        +Float prixUnitaire
    }
    class Alerte {
        +String id
        +TypeAlerte type
        +Int seuil
        +Boolean active
    }
    class Litige {
        +String id
        +String reference
        +String statut
    }

    Famille "1" --> "*" Produit : categorise
    Fournisseur "1" --> "*" Produit : fournit
    Produit "1" --> "*" StockDepot : reparti
    Depot "1" --> "*" StockDepot : stocke
    User "1" --> "*" Mouvement : saisit
    Produit "1" --> "*" Mouvement : impacte
    Fournisseur "1" --> "*" BonCommande : recoit
    BonCommande "1" --> "1..*" LigneCommande : contient
    Produit "1" --> "*" LigneCommande : vise
    Produit "1" --> "*" Alerte : surveille
    User "1" --> "*" Litige : suit
`,
  },
  {
    name: 'uasz_diag_13_objets.png',
    title: 'Diagramme 13 — Diagramme d Objets UML : Instance de Vente & Alerte',
    width: 1220,
    height: 480,
    fontSize: '19px',
    code: `
flowchart LR
    U1["<b><u>vendeur1 : User</u></b><br/>nom = Ousmane Fall<br/>role = VENDEUR<br/>actif = true"]
    M1["<b><u>mouv88 : Mouvement</u></b><br/>type = SORTIE<br/>quantite = 8 sacs<br/>mode = Wave"]
    P1["<b><u>prodCiment : Produit</u></b><br/>nom = Ciment SOCOCIM 50kg<br/>prixVente = 4800 FCFA<br/>stockMin = 20"]
    SD1["<b><u>sdEscale : StockDepot</u></b><br/>depot = Magasin Escale<br/><b>quantite = 12 (Sous seuil !)</b>"]
    AL1["<b><u>alerteCim : Alerte</u></b><br/>type = RUPTURE_IMMINENTE<br/>seuil = 20<br/>active = true"]

    U1 ==>|"enregistre"| M1
    M1 ==>|"deduit"| P1
    P1 ==>|"solde reel"| SD1
    SD1 ==>|"declenche"| AL1

    classDef obj fill:#FFFCFD,stroke:#1E3A8A,stroke-width:3px,color:#0F172A;
    classDef alertObj fill:#FDF2F6,stroke:#DC2626,stroke-width:3px,color:#991B1B;
    class U1,M1,P1,SD1 obj;
    class AL1 alertObj;
`,
  },
  {
    name: 'uasz_diag_14_deploiement.png',
    title: 'Diagramme 14 — Diagramme de Deploiement Physique & Cloud Unifie',
    width: 1220,
    height: 560,
    fontSize: '19px',
    code: `
flowchart LR
    subgraph Clients ["Postes & Terminaux Ziguinchor"]
        direction TB
        PC["<b>Poste Direction & Gestion</b><br/>Navigateur Desktop HTTPS"]
        POS["<b>Caisse Vendeur Comptoir</b><br/>Ecran + Lecteur Code EAN"]
        MOB["<b>Smartphones 4G / Wi-Fi</b><br/>Clients BTP & Fournisseurs"]
    end

    subgraph Cloud ["Noeud Cloud Unifie (Vercel Node 22 / Docker)"]
        direction TB
        SPA["<b>Frontend Statique CDN</b><br/>Bundle React 18 + Vite 5"]
        API["<b>Serveur Express + Swagger</b><br/>API REST /api/* & /api-docs"]
        DB[("<b>Base Relationnelle ACID</b><br/>Prisma Linux + SQLite/PG")]
        API <==> DB
    end

    subgraph Tiers ["Services Nationaux (+221)"]
        direction TB
        WAVE["<b>API Wave Mobile Money</b>"]
        OM["<b>API Sonatel Orange Money</b>"]
        SMS["<b>Passerelle Email & SMS</b>"]
    end

    PC & POS & MOB <==>|"HTTPS TLS 1.3"| SPA & API
    API ==>|"Webhooks & Alertes"| WAVE & OM & SMS

    classDef cl fill:#EFF6FF,stroke:#1D4ED8,stroke-width:2.5px,color:#1E3A8A;
    classDef cd fill:#FDF2F6,stroke:#C96C8E,stroke-width:2.5px,color:#0F172A;
    classDef ex fill:#DDF4E8,stroke:#15803D,stroke-width:2.5px,color:#14532D;
    class PC,POS,MOB cl;
    class SPA,API,DB cd;
    class WAVE,OM,SMS ex;
`,
  },
];

const onlyFilter = process.argv[2] || '';
for (const d of diagrams.filter((item) => !onlyFilter || item.name.includes(onlyFilter))) {
  const html = `<!DOCTYPE html>
<html>
<head>
  <meta charset="utf-8">
  <script src="https://cdn.jsdelivr.net/npm/mermaid@10/dist/mermaid.min.js"></script>
  <style>
    * { box-sizing: border-box; }
    html, body {
      margin: 0;
      padding: 12px 18px;
      background: #ffffff;
      font-family: Arial, Helvetica, sans-serif;
      width: 100vw;
      height: 100vh;
      overflow: hidden;
      display: flex;
      flex-direction: column;
    }
    h2 {
      color: #1e3a8a;
      font-size: 24px;
      font-weight: 800;
      margin: 0 0 8px 0;
      padding-bottom: 6px;
      border-bottom: 4px solid #1e3a8a;
      flex-shrink: 0;
    }
    #wrap {
      flex: 1;
      min-height: 0;
      width: 100%;
      display: flex;
      justify-content: center;
      align-items: center;
      overflow: hidden;
    }
    .mermaid {
      display: flex;
      justify-content: center;
      align-items: center;
    }
    svg foreignObject {
      overflow: visible !important;
    }
    .label {
      padding: 0 6px !important;
      font-weight: 700;
    }
  </style>
</head>
<body>
  <h2>${d.title}</h2>
  <div id="wrap">
    <div class="mermaid">
${d.code.trim()}
    </div>
  </div>
  <script>
    mermaid.initialize({
      startOnLoad: false,
      theme: 'default',
      themeVariables: {
        fontSize: '${d.fontSize || '19px'}',
        fontFamily: 'Arial, Helvetica, sans-serif',
        nodeTextColor: '#0f172a',
        edgeLabelBackground: '#ffffff',
      },
      flowchart: { useMaxWidth: false, htmlLabels: true, padding: 20, nodeSpacing: 28, rankSpacing: 34, curve: 'basis' },
      sequence: { useMaxWidth: false, actorFontSize: '18px', messageFontSize: '17px', noteFontSize: '16px', mirrorActors: true },
      state: { useMaxWidth: false, padding: 16 },
      class: { useMaxWidth: false, htmlLabels: false }
    });

    window.addEventListener('DOMContentLoaded', async () => {
      await mermaid.run();
      const wrap = document.getElementById('wrap');
      const svg = document.querySelector('.mermaid svg');
      if (svg && wrap) {
        svg.removeAttribute('width');
        svg.removeAttribute('height');
        svg.style.maxWidth = 'none';
        svg.style.maxHeight = 'none';

        const vb = svg.getAttribute('viewBox');
        let vbW = 0, vbH = 0;
        if (vb) {
          const parts = vb.trim().split(/[\\s,]+/).map(Number);
          vbW = parts[2];
          vbH = parts[3];
          svg.setAttribute('viewBox', (parts[0] - 8) + ' ' + (parts[1] - 8) + ' ' + (vbW + 16) + ' ' + (vbH + 16));
          vbW += 16;
          vbH += 16;
        } else {
          const bb = svg.getBBox();
          vbW = bb.width + 20;
          vbH = bb.height + 20;
          svg.setAttribute('viewBox', (bb.x - 10) + ' ' + (bb.y - 10) + ' ' + vbW + ' ' + vbH);
        }

        const availW = wrap.clientWidth - 10;
        const availH = wrap.clientHeight - 10;
        const scale = Math.min(availW / vbW, availH / vbH, 1.8);
        svg.style.width = Math.floor(vbW * scale) + 'px';
        svg.style.height = Math.floor(vbH * scale) + 'px';
      }
    });
  </script>
</body>
</html>`;

  fs.writeFileSync(TEMP_HTML, html, 'utf8');
  const outPath = path.join(CAPTURES_DIR, d.name);
  if (fs.existsSync(outPath)) fs.unlinkSync(outPath);

  const fileUrl = 'file:///' + TEMP_HTML.replace(/\\/g, '/');
  const cmd = `"${EDGE_PATH}" --headless=new --disable-gpu --force-device-scale-factor=2 --window-size=${d.width},${d.height} --virtual-time-budget=5000 --screenshot="${outPath}" "${fileUrl}"`;
  execSync(cmd, { stdio: 'pipe' });
  console.log(`Rendered HD 2x ${d.name} (${Math.round(fs.statSync(outPath).size / 1024)} KB)`);
}

if (fs.existsSync(TEMP_HTML)) fs.unlinkSync(TEMP_HTML);
console.log('ALL 14 HD RETINA 2X UASZ DIAGRAMS RENDERED SUCCESSFULLY!');
