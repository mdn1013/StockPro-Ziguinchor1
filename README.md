# StockPro Ziguinchor – Gestion Intelligente des Stocks de Quincaillerie
**Projet Opérationnel P1 – Licence 3 Ingénierie Informatique – UASZ**

---

## 1. Architecture du Projet

Le projet respecte à 100 % la structure exigée par le cahier des charges universitaire :

```text
stockpro-ziguinchor/
│
├── database/
│   ├── schema.sql              # Schéma PostgreSQL (14 tables 3NF, contraintes et index)
│   └── data.sql                # Jeu d'essai réaliste Casamance (produits, dépôts, comptes démo)
│
├── stockpro-backend/           # Backend Spring Boot 3 (Java 17)
│   ├── pom.xml                 # Dépendances Maven (JPA, Security, JWT, Swagger, iText, POI)
│   ├── src/main/resources/
│   │   └── application.yml     # Configuration PostgreSQL, JWT & Swagger-UI
│   └── src/main/java/com/stockpro/
│       ├── StockProApplication.java
│       ├── config/             # SecurityConfig.java, SwaggerConfig.java
│       ├── controller/         # Auth, Produit, Fournisseur, Commande, Stock, Mouvement, Alerte
│       ├── entity/             # Utilisateur, Produit, Categorie, Fournisseur, BonCommande, MouvementStock, Depot, Paiement
│       ├── repository/         # Interfaces Spring Data JPA
│       ├── service/            # VenteService (ACID), StockService, BonCommandeService, AlerteService
│       ├── dto/                # LoginRequest, JwtResponse, VenteRequest, VenteResponse, TransfertRequest
│       ├── security/           # JwtTokenProvider, JwtAuthenticationFilter
│       └── exception/          # GlobalExceptionHandler, StockInsuffisantException, ResourceNotFoundException
│
├── stockpro-frontend/          # Frontend Angular 17
│   ├── package.json
│   └── src/app/
│       ├── auth/               # Connexion & sélection des 3 rôles
│       ├── dashboard/          # KPIs réels, répartition des dépôts & Top ventes
│       ├── produits/           # Catalogue, recherche code-barres EAN-13, seuils
│       ├── categories/         # Catégories de quincaillerie
│       ├── fournisseurs/       # Annuaire des grossistes
│       ├── commandes/          # Cycle des 4 états (Brouillon -> Validé -> Reçu -> Soldé) & Wave
│       ├── stocks/             # Multi-dépôts (Boutout, Escale, Tilène) & Transferts
│       ├── mouvements/         # Caisse enregistreuse vendeur, déduction atomique & ticket
│       ├── depots/             # Fiches des dépôts physiques
│       ├── alertes/            # Alertes stock minimum et péremption J-30/J-7
│       ├── rapports/           # Exports PDF et Excel
│       ├── utilisateurs/       # Administration des accès et rôles
│       └── shared/             # Barre de navigation responsive
│
└── docker-compose.yml          # Déploiement conteneurisé complet (PostgreSQL + Spring + Angular)
```

---

## 2. Les 3 Rôles & Comptes de Démonstration

| Rôle Métier | Email Démo | Mot de passe | Prérogatives |
| :--- | :--- | :--- | :--- |
| **Administrateur** | `admin@stockpro.sn` | `Admin123!` | Contrôle total, création/gestion des comptes, dépôts, rapports financiers, audit. |
| **Gestionnaire de stock** | `gestionnaire@stockpro.sn` | `Gestionnaire123!` | Produits, réceptions marchandises, inventaires, transferts multi-dépôts, alertes, bons de commande. |
| **Vendeur Commercial** | `vendeur@stockpro.sn` | `Vendeur123!` | Caisse enregistreuse, vente au comptoir avec déduction atomique, impression reçu fiscal. |

---

## 3. Lancement Rapide

### Option 1 : Déploiement Conteneurisé avec Docker
```bash
docker-compose up -d
```
- **PostgreSQL 16 :** `localhost:5432` (Base : `stockpro_db`, User : `stockpro_user`)
- **Backend Spring Boot :** `http://localhost:8080/api`
- **Swagger Documentation :** `http://localhost:8080/api/swagger-ui.html`
- **Frontend Angular :** `http://localhost:4200`

### Option 2 : Application Pré-compilée Immédiate
- **Interface Web directe :** `http://localhost:5173`
- **API REST :** `http://localhost:3001/api`
