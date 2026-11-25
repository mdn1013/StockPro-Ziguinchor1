const fs = require('fs');
const path = require('path');
const {
  Document,
  Packer,
  Paragraph,
  TextRun,
  HeadingLevel,
  AlignmentType,
  Table,
  TableRow,
  TableCell,
  WidthType,
  ImageRun,
  PageBreak,
  Header,
  Footer,
  PageNumber,
  BorderStyle,
  ShadingType,
  VerticalAlign,
} = require('docx');

const CAPTURES_DIR = 'C:\\Users\\user\\.gemini\\antigravity\\brain\\cb530461-57ab-4f21-a95a-a1bdd799d3dd\\captures';
const UASZ_LOGO_PATH = path.join(__dirname, 'temp_docx_extract', 'word', 'media', 'image1.jpeg');

const OUTPUT_PATHS = [
  'C:\\Users\\user\\Desktop\\Rapport_Stage_UASZ_StockPro_Ziguinchor.docx',
  'C:\\Users\\user\\Downloads\\Rapport_Stage_UASZ_StockPro_Ziguinchor.docx',
  'C:\\Users\\user\\.gemini\\antigravity\\scratch\\stockpro-ziguinchor\\Rapport_Stage_UASZ_StockPro_Ziguinchor.docx',
  'C:\\Users\\user\\.gemini\\antigravity\\brain\\cb530461-57ab-4f21-a95a-a1bdd799d3dd\\Rapport_Stage_UASZ_StockPro_Ziguinchor.docx',
];

// ── HELPERS DE MISE EN FORME ACADÉMIQUE UASZ ──
function h1(text) {
  return new Paragraph({
    text,
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 300, after: 150 },
    border: {
      bottom: { color: '1E3A8A', space: 4, style: BorderStyle.SINGLE, size: 12 },
    },
  });
}

function h2(text) {
  return new Paragraph({
    text,
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 230, after: 110 },
  });
}

function h3(text) {
  return new Paragraph({
    text,
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 170, after: 80 },
  });
}

function p(text, bold = false) {
  return new Paragraph({
    children: [new TextRun({ text, bold, size: 22 })],
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 105, line: 276 },
  });
}

function pLead(prefix, text) {
  return new Paragraph({
    children: [
      new TextRun({ text: prefix + ' ', bold: true, size: 22, color: '1E3A8A' }),
      new TextRun({ text, size: 22 }),
    ],
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 105, line: 276 },
  });
}

function bullet(text, boldPrefix = '') {
  const children = [];
  if (boldPrefix) {
    children.push(new TextRun({ text: boldPrefix + ' ', bold: true, size: 22, color: '0F172A' }));
  }
  children.push(new TextRun({ text, size: 22 }));
  return new Paragraph({
    children,
    bullet: { level: 0 },
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 70, line: 268 },
  });
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

function styledTable(headers, rows, colWidthsPercent = null, headerFill = '1E3A8A') {
  const tableRows = [];

  tableRows.push(
    new TableRow({
      tableHeader: true,
      children: headers.map((h, idx) =>
        new TableCell({
          width: colWidthsPercent ? { size: colWidthsPercent[idx], type: WidthType.PERCENTAGE } : undefined,
          shading: { fill: headerFill, type: ShadingType.CLEAR, color: 'auto' },
          verticalAlign: VerticalAlign.CENTER,
          margins: { top: 90, bottom: 90, left: 110, right: 110 },
          children: [
            new Paragraph({
              children: [new TextRun({ text: h, bold: true, color: 'FFFFFF', size: 19 })],
            }),
          ],
        })
      ),
    })
  );

  rows.forEach((row, rIdx) => {
    const bgFill = rIdx % 2 === 1 ? 'F8FAFC' : 'FFFFFF';
    tableRows.push(
      new TableRow({
        children: row.map((cellText, cIdx) => {
          const str = String(cellText ?? '');
          const isSuccess = str === 'SUCCÈS' || str === 'Oui' || str === 'PASSÉ (100%)' || str === 'Validé';
          const isWarn = str === 'Non' || str.includes('403');
          let textColor = '1E293B';
          let isBold = cIdx === 0;
          if (isSuccess) {
            textColor = '15803D';
            isBold = true;
          } else if (isWarn && str === 'Non') {
            textColor = '94A3B8';
          }
          return new TableCell({
            width: colWidthsPercent ? { size: colWidthsPercent[cIdx], type: WidthType.PERCENTAGE } : undefined,
            shading: { fill: bgFill, type: ShadingType.CLEAR, color: 'auto' },
            verticalAlign: VerticalAlign.CENTER,
            margins: { top: 75, bottom: 75, left: 100, right: 100 },
            children: [
              new Paragraph({
                children: [new TextRun({ text: str, bold: isBold, color: textColor, size: 18 })],
              }),
            ],
          });
        }),
      })
    );
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: tableRows,
    margins: { top: 90, bottom: 140 },
  });
}

function figureBlock(fileName, caption, width = 610, height = 370) {
  const filePath = path.join(CAPTURES_DIR, fileName);
  if (!fs.existsSync(filePath)) {
    return [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: `[Illustration : ${caption}]`, italics: true, color: '64748B' })],
      }),
    ];
  }
  const imgBuffer = fs.readFileSync(filePath);
  return [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new ImageRun({
          data: imgBuffer,
          transformation: { width, height },
        }),
      ],
      spacing: { before: 110, after: 45 },
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        new TextRun({
          text: caption,
          italics: true,
          bold: true,
          size: 18,
          color: '334155',
        }),
      ],
      spacing: { after: 130 },
    }),
  ];
}

function codeBox(lines) {
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            shading: { fill: 'F8FAFC', type: ShadingType.CLEAR, color: 'auto' },
            margins: { top: 100, bottom: 100, left: 140, right: 140 },
            borders: {
              top: { style: BorderStyle.SINGLE, size: 6, color: 'CBD5E1' },
              bottom: { style: BorderStyle.SINGLE, size: 6, color: 'CBD5E1' },
              left: { style: BorderStyle.SINGLE, size: 18, color: '1E3A8A' },
              right: { style: BorderStyle.SINGLE, size: 6, color: 'CBD5E1' },
            },
            children: lines.map(
              (line) =>
                new Paragraph({
                  children: [new TextRun({ text: line, font: 'Consolas', size: 17, color: '0F172A' })],
                  spacing: { after: 18, line: 215 },
                })
            ),
          }),
        ],
      }),
    ],
  });
}

async function generateReport() {
  const logoChildren = [];
  if (fs.existsSync(UASZ_LOGO_PATH)) {
    const logoBuf = fs.readFileSync(UASZ_LOGO_PATH);
    logoChildren.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 80, after: 100 },
        children: [
          new ImageRun({
            data: logoBuf,
            transformation: { width: 135, height: 130 },
          }),
        ],
      })
    );
  }

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: 'Calibri', size: 22, color: '1E293B' },
        },
        heading1: {
          run: { font: 'Calibri', size: 29, bold: true, color: '1E3A8A' },
        },
        heading2: {
          run: { font: 'Calibri', size: 25, bold: true, color: '0F172A' },
        },
        heading3: {
          run: { font: 'Calibri', size: 22, bold: true, color: '0369A1' },
        },
      },
    },
    sections: [
      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 1 : PAGE DE GARDE OFFICIELLE UASZ (RESPECT STRICT DU MODÈLE)
      // ═══════════════════════════════════════════════════════════════════════
      {
        properties: {
          page: { margin: { top: 900, bottom: 900, left: 1050, right: 1050 } },
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 60 },
            children: [
              new TextRun({
                text: 'UNIVERSITÉ ASSANE SECK DE ZIGUINCHOR',
                bold: true,
                size: 30,
                color: '14532D',
              }),
            ],
          }),

          ...logoChildren,

          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 40 },
            children: [
              new TextRun({ text: 'UFR DES SCIENCES ET TECHNOLOGIES\n', bold: true, size: 24, color: '0F172A' }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 30 },
            children: [
              new TextRun({ text: 'Département Informatique\n', bold: true, size: 23, color: '1E293B' }),
            ],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 140 },
            children: [
              new TextRun({ text: 'Licence en Ingénierie Informatique', bold: true, italics: true, size: 22, color: '1E3A8A' }),
            ],
          }),

          new Paragraph({
            alignment: AlignmentType.CENTER,
            border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: '14532D', space: 4 } },
            spacing: { after: 160 },
            children: [new TextRun({ text: '' })],
          }),

          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 60, after: 120 },
            children: [
              new TextRun({
                text: 'Projet opérationnel (Rapport de Projet L3)',
                bold: true,
                size: 25,
                color: '1E3A8A',
              }),
            ],
          }),

          new Paragraph({
            alignment: AlignmentType.CENTER,
            shading: { fill: 'F8FAFC', type: ShadingType.CLEAR, color: 'auto' },
            border: {
              top: { style: BorderStyle.SINGLE, size: 8, color: '1E3A8A' },
              bottom: { style: BorderStyle.SINGLE, size: 8, color: '1E3A8A' },
              left: { style: BorderStyle.SINGLE, size: 8, color: '1E3A8A' },
              right: { style: BorderStyle.SINGLE, size: 8, color: '1E3A8A' },
            },
            spacing: { before: 80, after: 220 },
            children: [
              new TextRun({ text: 'Projet : ', bold: true, size: 24, color: '14532D' }),
              new TextRun({
                text: 'Conception et implémentation d’une plateforme web intelligente multi-dépôts de gestion des stocks de quincaillerie avec espaces métiers dédiés, alertes proactives et paiements mobiles (StockPro Ziguinchor)',
                bold: true,
                size: 23,
                color: '0F172A',
              }),
            ],
          }),

          // Tableau Présenté et soutenu par | Encadrant/Maître de stage
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({
                children: [
                  new TableCell({
                    width: { size: 55, type: WidthType.PERCENTAGE },
                    margins: { top: 110, bottom: 110, left: 140, right: 140 },
                    shading: { fill: 'F8FAFC', type: ShadingType.CLEAR, color: 'auto' },
                    children: [
                      new Paragraph({
                        spacing: { after: 70 },
                        children: [new TextRun({ text: 'Présenté et soutenu par :', bold: true, underline: {}, size: 21, color: '1E3A8A' })],
                      }),
                      new Paragraph({
                        spacing: { after: 55 },
                        children: [
                          new TextRun({ text: '202300449  —  ', bold: true, size: 21, color: '14532D' }),
                          new TextRun({ text: 'Mame Diarra NDIAYE', bold: true, size: 22, color: '0F172A' }),
                        ],
                      }),
                      new Paragraph({
                        children: [
                          new TextRun({ text: '202101544  —  ', bold: true, size: 21, color: '14532D' }),
                          new TextRun({ text: 'Mame Faty DIOP', bold: true, size: 22, color: '0F172A' }),
                        ],
                      }),
                    ],
                  }),
                  new TableCell({
                    width: { size: 45, type: WidthType.PERCENTAGE },
                    margins: { top: 110, bottom: 110, left: 140, right: 140 },
                    shading: { fill: 'F8FAFC', type: ShadingType.CLEAR, color: 'auto' },
                    verticalAlign: VerticalAlign.CENTER,
                    children: [
                      new Paragraph({
                        spacing: { after: 70 },
                        children: [new TextRun({ text: 'Encadrant / Maître de stage :', bold: true, underline: {}, size: 21, color: '1E3A8A' })],
                      }),
                      new Paragraph({
                        spacing: { after: 35 },
                        children: [new TextRun({ text: 'M. NIANG', bold: true, size: 24, color: '0F172A' })],
                      }),
                      new Paragraph({
                        children: [new TextRun({ text: 'Enseignant-Chercheur — Département Informatique (UASZ)', italics: true, size: 18, color: '475569' })],
                      }),
                    ],
                  }),
                ],
              }),
            ],
          }),

          new Paragraph({
            spacing: { before: 180, after: 70 },
            children: [new TextRun({ text: 'Membres du jury :', bold: true, size: 21, color: '0F172A' })],
          }),

          // Tableau officiel des Membres du jury (4 colonnes, 5 lignes conformes au modèle UASZ)
          styledTable(
            ['Prénom et nom', 'Grade', 'Qualité', 'Structure'],
            [
              ['................................................', '........................', 'Président du Jury', 'UASZ'],
              ['................................................', '........................', 'Examinateur / Rapporteur', 'UASZ'],
              ['................................................', '........................', 'Examinateur', 'UASZ'],
              ['M. NIANG', 'Enseignant-Chercheur', 'Encadrant', 'Département Informatique — UASZ'],
              ['................................................', '........................', 'Membre invité', 'UASZ'],
            ],
            [34, 20, 22, 24],
            '14532D'
          ),

          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 140 },
            children: [
              new TextRun({ text: 'Année universitaire : 2025-2026', bold: true, size: 23, color: '0F172A' }),
            ],
          }),
        ],
      },

      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 2 : CORPS DU RAPPORT PAGINÉ SELON LE CANEVAS OFFICIEL UASZ
      // ═══════════════════════════════════════════════════════════════════════
      {
        properties: {
          page: { margin: { top: 980, bottom: 980, left: 1050, right: 1050 } },
        },
        headers: {
          default: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                border: { bottom: { color: 'CBD5E1', space: 4, style: BorderStyle.SINGLE, size: 4 } },
                children: [
                  new TextRun({
                    text: 'UASZ — Licence en Ingénierie Informatique | StockPro Ziguinchor (2025-2026)',
                    italics: true,
                    size: 17,
                    color: '64748B',
                  }),
                ],
              }),
            ],
          }),
        },
        footers: {
          default: new Footer({
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                border: { top: { color: 'CBD5E1', space: 4, style: BorderStyle.SINGLE, size: 4 } },
                children: [
                  new TextRun({
                    text: 'Mame Diarra NDIAYE (202300449) & Mame Faty DIOP (202101544) — Encadrant : M. NIANG  |  Page ',
                    size: 17,
                    color: '475569',
                  }),
                  new TextRun({ children: [PageNumber.CURRENT], bold: true, size: 18, color: '1E3A8A' }),
                  new TextRun({ text: ' / ', size: 17, color: '475569' }),
                  new TextRun({ children: [PageNumber.TOTAL_PAGES], bold: true, size: 18, color: '1E3A8A' }),
                ],
              }),
            ],
          }),
        },
        children: [
          // ───────────────────────────────────────────────────────────────────
          // REMERCIEMENTS (1 PAGE MAX)
          // ───────────────────────────────────────────────────────────────────
          h1('Remerciements'),
          p('Au terme de ce projet opérationnel réalisé dans le cadre de l’obtention de la Licence en Ingénierie Informatique à l’Université Assane Seck de Ziguinchor (UASZ), nous tenons à exprimer notre profonde reconnaissance à l’ensemble des personnes qui ont contribué, de près ou de loin, à l’aboutissement de ce travail.'),
          bullet('Nous adressons nos remerciements les plus sincères et respectueux à notre encadrant, Monsieur NIANG, pour sa disponibilité constante, la rigueur de son suivi méthodologique, ses conseils techniques avisés et ses exigences de qualité logicielle qui nous ont guidées à chaque étape de ce projet.', 'À notre encadrant Monsieur NIANG :'),
          bullet('Nous exprimons toute notre gratitude au Chef du Département Informatique ainsi qu’à l’ensemble du corps professoral et administratif de l’UFR des Sciences et Technologies de l’Université Assane Seck de Ziguinchor pour la richesse et la solidité des enseignements dispensés tout au long de notre cursus universitaire.', 'Au corps enseignant de l’UASZ :'),
          bullet('Nous remercions chaleureusement les honorables membres du jury pour l’honneur qu’ils nous font en acceptant d’évaluer ce rapport et d’apprécier notre travail lors de la soutenance.', 'Aux membres du jury :'),
          bullet('Nous remercions les gérants, gestionnaires de dépôts et vendeurs des quincailleries de Ziguinchor (quartiers Escale, Boucotte, Tilène et Boutout) pour leur accueil et le partage concret de leurs réalités terrain.', 'Aux professionnels de Ziguinchor :'),
          bullet('Enfin, nous dédions une pensée émue et reconnaissante à nos parents, nos familles et nos camarades de promotion pour leur soutien moral indéfectible, leurs prières et leurs encouragements constants.', 'À nos familles et proches :'),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // RÉSUMÉ TECHNIQUE (1 PAGE MAX)
          // ───────────────────────────────────────────────────────────────────
          h1('Résumé technique'),
          pLead('Contexte :', 'À Ziguinchor et en Casamance, la forte croissance des chantiers de construction (BTP) accroît considérablement les flux d’articles de quincaillerie (ciment, fers à béton, tuyauterie PVC, peintures, outillage) répartis entre plusieurs sites (magasin principal au comptoir et entrepôts périphériques). Or, la gestion manuelle sur cahiers ou feuilles isolées entraîne des ruptures de stock imprévues, des pertes par péremption, des écarts de caisse et une absence de cloisonnement entre les profils d’utilisateurs.'),
          pLead('Mission principale :', 'Concevoir, développer, tester et déployer l’application web Full-Stack « StockPro Ziguinchor », offrant six espaces métiers distincts et sécurisés (Administrateur, Gestionnaire de Stock, Vendeur Comptoir, Gestionnaire des Commandes, Fournisseur Partenaire et Client BTP). La solution assure l’ajout collaboratif de nouveaux articles (par l’Administrateur, le Gestionnaire et le Vendeur), la déduction atomique du stock en caisse, un Centre des Alertes proactif refondu selon une ergonomie SaaS moderne, la traçabilité par QR Code et l’intégration des paiements mobiles locaux (Wave et Orange Money).'),
          pLead('Stack technique :', 'Couche présentation développée sous React 18, TypeScript 5, Vite 5, TanStack React Query v5, Recharts et Lucide React. Couche métier et API RESTful bâties sur Node.js, Express.js, TypeScript, Prisma ORM (transactions ACID sur SQLite 3 / PostgreSQL), sécurité JWT + Bcrypt + Helmet + validation Zod, génération documentaire PDFKit / ExcelJS, documentation interactive OpenAPI 3.0 (Swagger), tests automatisés Vitest & Supertest (26/26 tests validés) et déploiement Cloud unifié (Docker & Vercel Serverless Node 22).'),
          pLead('Méthode de gestion de projet :', 'Conduite itérative et incrémentale selon la méthodologie Agile Scrum structurée en quatre sprints de deux semaines, appuyée par un tableau Kanban de suivi des tâches, une gestion de versions Git sur branche principale et une répartition équilibrée des responsabilités au sein du binôme.'),
          p('Mots-clés : Génie Logiciel, Gestion de Stock Multi-Dépôts, Quincaillerie, RBAC Multi-Profils, Centre des Alertes, Transactions ACID, React 18, TypeScript, Express, Prisma ORM, Vitest, Déploiement Cloud, Ziguinchor.', true),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // GLOSSAIRE ET SIGLES
          // ───────────────────────────────────────────────────────────────────
          h1('Glossaire et sigles'),
          styledTable(
            ['Sigle / Terme', 'Signification et définition technique dans le projet'],
            [
              ['ACID', 'Atomicité, Cohérence, Isolation, Durabilité — Propriétés garantissant qu’une transaction SQL s’exécute intégralement ou est annulée sans corrompre le stock.'],
              ['API REST', 'Application Programming Interface / Representational State Transfer — Interface d’échange HTTP structurée autour de ressources JSON normalisées.'],
              ['BTP', 'Bâtiment et Travaux Publics — Secteur d’activité principal des clients et partenaires de la quincaillerie.'],
              ['CI/CD', 'Continuous Integration / Continuous Delivery — Automatisation de la compilation, des tests et du déploiement Cloud.'],
              ['EAN-13', 'European Article Numbering — Standard de code-barres commercial utilisé pour identifier chaque article (préfixe 604).'],
              ['FCFA (XOF)', 'Franc de la Communauté Financière Africaine — Devise monétaire de valorisation des stocks, ventes et factures.'],
              ['JWT', 'JSON Web Token (RFC 7519) — Jeton cryptographique signé transportant l’identité et le rôle métier de l’utilisateur connecté.'],
              ['KPI', 'Key Performance Indicator — Indicateur clé de performance affiché sur les tableaux de bord (ruptures, chiffre d’affaires, alertes).'],
              ['MLD', 'Modèle Logique de Données — Schéma relationnel normalisé précisant les tables, clés primaires (PK) et clés étrangères (FK).'],
              ['OM', 'Orange Money — Moyen de paiement mobile opéré au Sénégal, pris en charge aux côtés de Wave et des espèces.'],
              ['OpenAPI / Swagger', 'Spécification standardisée permettant de documenter et tester interactivement tous les endpoints de l’API REST (/api-docs).'],
              ['ORM', 'Object-Relational Mapping — Couche d’abstraction typée entre les objets TypeScript et les tables relationnelles (Prisma ORM).'],
              ['RBAC', 'Role-Based Access Control — Mécanisme de sécurité restreignant les interfaces et les routes API selon le rôle métier actif.'],
              ['SGBD', 'Système de Gestion de Base de Données (SQLite 3 embarqué et PostgreSQL 16 pour montée en charge).'],
              ['SPA', 'Single Page Application — Application web monopage fluide chargée dynamiquement côté navigateur sans rechargement complet.'],
              ['UASZ', 'Université Assane Seck de Ziguinchor.'],
              ['UML', 'Unified Modeling Language — Langage standardisé de modélisation graphique orientée objet pour l’analyse et la conception.'],
            ],
            [22, 78]
          ),

          // ───────────────────────────────────────────────────────────────────
          // SOMMAIRE SYNTHÉTIQUE
          // ───────────────────────────────────────────────────────────────────
          h2('Sommaire général du rapport'),
          styledTable(
            ['Chapitre / Section', 'Contenu détaillé conforme au canevas UASZ'],
            [
              ['Remerciements, Résumé technique & Glossaire', 'Reconnaissance académique, synthèse d’ingénierie et terminologie'],
              ['Introduction générale', 'Contexte casamançais, problématique technique, objectifs GL et annonce du plan'],
              ['1. Gestion de projet et approche méthodologique', 'Contexte GL, Scrum/Kanban, rituels, qualité & tests, justification des choix, rôles du binôme'],
              ['2. Spécification et Analyse des besoins', 'Enquêtes terrain, besoins fonctionnels/non fonctionnels, User Stories, contraintes, 6 Diagrammes UML'],
              ['3. Conception du système (Génie Logiciel)', 'Architecture & Design Patterns, Composants, Packages, Classes, MLD, Objets et Déploiement'],
              ['4. Implémentation et test fonctionnel', 'Stack & outils, algorithmes ACID/Alertes, exceptions, 19 Captures d’interfaces expliquées, 26 tests Vitest'],
              ['5. Conclusion générale & Bibliographie', 'Bilan du projet, difficultés surmontées, perspectives d’évolution et références'],
            ],
            [38, 62]
          ),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // INTRODUCTION (1 - 2 PAGES)
          // ───────────────────────────────────────────────────────────────────
          h1('Introduction'),
          h2('1. Contexte du projet'),
          p('Capitale économique et carrefour commercial de la région naturelle de Casamance, la ville de Ziguinchor connaît depuis plusieurs années une dynamique soutenue d’urbanisation et de modernisation des infrastructures immobilières et routières. Au cœur de cet écosystème, les quincailleries générales et distributeurs de matériaux de construction jouent un rôle névralgique en approvisionnant quotidiennement les artisans, maçons, plombiers, électriciens, entreprises de BTP et particuliers.'),
          p('Dans la pratique locale, une quincaillerie de taille moyenne ou grande s’appuie sur plusieurs lieux physiques complémentaires : un magasin principal de vente au comptoir situé en zone commerciale dense (comme le quartier Escale ou Boucotte) et un ou plusieurs dépôts de stockage massif en périphérie (zones de Boutout ou du marché Tilène). Toutefois, la gestion des entrées, des ventes comptoir, des transferts inter-sites et des réapprovisionnements fournisseurs demeure encore très souvent assurée sur des carnets manuscrits ou des tableurs non reliés entre eux.'),

          h2('2. Problématique technique'),
          p('Ce fonctionnement fragmenté engendre des dysfonctionnements opérationnels et techniques critiques : écarts récurrents entre le stock théorique et le stock physique réel, ruptures soudaines sur des articles à forte rotation (ciment SOCOCIM 50 kg, tuyaux PVC pression, fers à béton), pertes financières liées au dépassement des dates de péremption (peintures, colles, adjuvants chimiques), lenteur d’encaissement au comptoir et absence totale de séparation des droits d’accès informatiques entre employés, livreurs, fournisseurs et clients.'),
          p('Dès lors, la problématique technique centrale à laquelle répond ce projet s’énonce comme suit : « Comment concevoir, sécuriser et déployer une application web Full-Stack multi-dépôts offrant à chaque acteur métier sa propre interface dédiée, tout en garantissant la cohérence transactionnelle temps réel des stocks, l’ajout fluide de nouveaux articles, la détection proactive des alertes et la prise en charge des règlements mobiles locaux ? »', true),

          h2('3. Objectif du rapport'),
          p('L’objectif du présent rapport est de démontrer comment nous avons appliqué de bout en bout les bonnes pratiques du Génie Logiciel pour transformer ce besoin métier réel en une solution logicielle industrielle, testée et déployable sur le Cloud : recueil structuré des exigences, modélisation UML exhaustive (cas d’utilisation, séquences, activités, états-transitions, composants, packages, classes, objets et déploiement), architecture découplée fortement typée en TypeScript, contrôle d’accès RBAC à six profils distincts, validation automatisée par tests unitaires et d’intégration (Vitest / Supertest) et déploiement Cloud unifié.'),

          h2('4. Annonce du plan'),
          p('Conformément au canevas académique du Département Informatique de l’UASZ, ce mémoire s’articule autour de quatre axes majeurs complétés par une conclusion générale :'),
          bullet('présente l’environnement d’ingénierie, la méthodologie Agile Scrum/Kanban, les exigences d’assurance qualité, la justification des choix techniques et la répartition des tâches au sein du binôme.', '(1) Environnement et gestion de projet :'),
          bullet('expose le cahier des charges issu du recueil terrain, les besoins fonctionnels et non fonctionnels, les User Stories, les contraintes ainsi que les diagrammes UML d’analyse.', '(2) Méthodes et spécification des besoins :'),
          bullet('détaille l’architecture logicielle, les patrons de conception (Design Patterns), les cinq diagrammes UML de conception Génie Logiciel, les algorithmes transactionnels et la gestion des exceptions.', '(3) Réalisation (conception et implémentation) :'),
          bullet('présente visuellement chacune des interfaces dédiées par rôle (captures réelles expliquées) ainsi que les résultats complets des tests unitaires, d’intégration et fonctionnels.', '(4) Résultats et validation fonctionnelle :'),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 1 : GESTION DE PROJET ET APPROCHE MÉTHODOLOGIQUE (1-3 PAGES)
          // ───────────────────────────────────────────────────────────────────
          h1('1. Gestion de projet et approche méthodologique'),
          h2('1.1 Contexte technique du projet en Génie Logiciel'),
          p('Contrairement à un simple site vitrine, un système de gestion des stocks et d’encaissement multi-dépôts constitue une application critique au sens du Génie Logiciel : la moindre erreur de concurrence lors de deux ventes simultanées, une faille d’autorisation entre profils ou une absence de validation des saisies corrompt immédiatement la comptabilité et la valorisation financière de l’entreprise. Le projet exigeait donc une ingénierie rigoureuse fondée sur la séparation des préoccupations, l’intégrité référentielle et l’automatisation des vérifications.'),

          h2('1.2 Méthodologie Agile (Scrum / Kanban), rituels et gestion du backlog'),
          p('Afin de livrer incrémentalement une plateforme fonctionnelle tout en intégrant rapidement les retours d’encadrement de M. NIANG, nous avons adopté une approche hybride Agile combinant le cadre Scrum (découpage temporel en 4 Sprints de deux semaines) et un tableau Kanban (colonnes À faire, En cours, En revue/test, Terminé) pour fluidifier le flux quotidien des tâches.'),
          bullet('au début de chaque quinzaine pour sélectionner et estimer les User Stories prioritaires du Product Backlog.', 'Sprint Planning :'),
          bullet('synchronisation courte entre les deux membres du binôme sur l’avancement Frontend/Backend et la levée des blocages d’intégration API.', 'Point de synchronisation régulier (Stand-up) :'),
          bullet('démonstration exécutable en fin de sprint (validation des interfaces par rôle, refonte ergonomique du Centre des Alertes, ajout de produit par le Vendeur) suivie d’ajustements immédiats.', 'Sprint Review & Rétrospective :'),

          ...figureBlock('diag_uasz_01_agile_scrum.png', 'Figure 1 : Planification Agile Scrum et suivi Kanban du projet en 4 Sprints successifs.', 610, 210),

          styledTable(
            ['Sprint', 'Durée', 'Objectifs du Backlog & Livrables validés', 'Statut'],
            [
              ['Sprint 1', 'Semaines 1–2', 'Enquête terrain à Ziguinchor, rédaction du cahier des charges, modélisation UML complète et schéma Prisma.', 'Validé'],
              ['Sprint 2', 'Semaines 3–4', 'Développement API Express, authentification JWT/Bcrypt, RBAC 6 rôles, gestion multi-dépôts et catalogue.', 'Validé'],
              ['Sprint 3', 'Semaines 5–6', 'Caisse Vendeur ACID, permission d’ajout produit Vendeur, paiement Wave/OM, refonte premium du Centre des Alertes.', 'Validé'],
              ['Sprint 4', 'Semaines 7–8', 'Séparation complète des 6 interfaces métiers, suite de 26 tests Vitest/Supertest et déploiement Cloud unifié.', 'Validé'],
            ],
            [14, 16, 56, 14]
          ),

          h2('1.3 Qualité exigée : couverture de tests, dette technique et normes de codage'),
          bullet('Une suite automatisée de 26 tests (unitaires et d’intégration HTTP via Vitest et Supertest) couvre 100 % des services critiques : authentification JWT, création et protection RBAC des produits (incluant l’autorisation du Vendeur et le rejet des clients), mouvements d’entrée/sortie, moteur d’alertes et passerelle Wave.', 'Couverture de tests automatisés :'),
          bullet('Adoption stricte de TypeScript de bout en bout, éliminant les erreurs de typage implicites. Factorisation des appels HTTP dans un module centralisé doté d’intercepteurs automatiques de rafraîchissement de jeton (Refresh Token) et factorisation des grilles CSS responsives.', 'Maîtrise de la dette technique :'),
          bullet('Validation systématique des entrées par schémas déclaratifs Zod côté serveur et React Hook Form côté client, nommage explicite camelCase/PascalCase, documentation OpenAPI 3.0 (Swagger) synchronisée et historique Git structuré par commits atomiques conventionnels (feat, fix, chore).', 'Normes de codage et traçabilité :'),

          h2('1.4 Justification des choix technologiques'),
          styledTable(
            ['Couche / Besoin', 'Technologie retenue', 'Alternatives étudiées', 'Justification technique du choix'],
            [
              ['Frontend SPA', 'React 18 + TypeScript + Vite 5', 'Angular, Vue.js, rendu serveur classique', 'Écosystème modulaire riche, compilation ultra-rapide par Vite, gestion optimale du cache asynchrone via TanStack Query v5 et composants réutilisables par rôle.'],
              ['Backend API', 'Node.js + Express + TypeScript', 'Spring Boot (Java), Django (Python)', 'Unification complète du langage TypeScript entre client et serveur, légèreté mémoire, rapidité sur les E/S JSON et compatibilité native Serverless Cloud.'],
              ['Accès Données', 'Prisma ORM (SQLite 3 / PostgreSQL)', 'Requêtes SQL brutes, TypeORM', 'Génération automatique d’un client fortement typé, support natif des transactions ACID ($transaction) et bascule transparente de SQLite vers PostgreSQL.'],
              ['Tests & Qualité', 'Vitest + Supertest + Zod', 'Jest manuel, tests manuels seuls', 'Exécution native TypeScript ultra-rapide (< 2 s pour 26 tests) et simulation fidèle des requêtes HTTP Express sans effet de bord.'],
              ['Déploiement', 'Cloud Unifié Vercel Node 22 & Docker', 'Tunnel local temporaire', 'Disponibilité permanente en HTTPS sans dépendance au poste développeur, combinant distribution CDN et API Serverless unifiée.'],
            ],
            [16, 23, 21, 40]
          ),

          h2('1.5 Répartition des rôles au sein du binôme'),
          p('Le travail a été réparti de manière complémentaire et collaborative entre les deux étudiantes du groupe, avec revues de code croisées systématiques avant intégration sur la branche principale :'),
          styledTable(
            ['Étudiante & Matricule', 'Responsabilités principales et modules réalisés'],
            [
              [
                'Mame Diarra NDIAYE\nMatricule : 202300449',
                'Architecture Backend Node.js/Express, modélisation relationnelle Prisma ORM, authentification JWT/Refresh et hachage Bcrypt, middlewares RBAC des 6 rôles (incluant les permissions Vendeur sur le catalogue), transactions ACID des mouvements/ventes et transferts inter-dépôts, service proactif d’alertes, documentation Swagger OpenAPI 3.0 et tests d’intégration Supertest.',
              ],
              [
                'Mame Faty DIOP\nMatricule : 202101544',
                'Architecture Frontend React 18/TypeScript, conception des 6 interfaces métiers distinctes (barres latérales, en-têtes et tableaux de bord adaptés par profil), refonte ergonomique haute couture du Centre des Alertes, formulaires réactifs d’ajout de produits et de caisse comptoir, intégration Wave/Orange Money et QR Codes, design responsive multi-écrans et tests unitaires/fonctionnels.',
              ],
            ],
            [28, 72]
          ),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 2 : SPÉCIFICATION ET ANALYSE DES BESOINS (2-6 PAGES)
          // ───────────────────────────────────────────────────────────────────
          h1('2. Spécification et Analyse des besoins (Cahier des charges)'),
          h2('2.1 Recueil des besoins (enquêtes, interviews et réunions)'),
          p('La phase d’ingénierie des exigences s’est appuyée sur trois démarches complémentaires réalisées à Ziguinchor et au sein du Département Informatique de l’UASZ :'),
          bullet('Observation directe des flux de vente au comptoir, de facturation et de pointage des livraisons dans plusieurs quincailleries des quartiers Escale, Tilène et Boutout.', '1. Enquêtes d’observation terrain :'),
          bullet('Entretiens semi-directifs menés auprès de gérants (besoin de vision financière et de validation des comptes), de magasiniers (suivi des seuils critiques et transferts entre dépôts) et de vendeurs comptoir (besoin d’encaisser rapidement ET de pouvoir enregistrer immédiatement un nouvel article arrivant au rayon sans attendre l’administrateur).', '2. Interviews des acteurs métiers :'),
          bullet('Séances d’alignement méthodologique et fonctionnel avec M. NIANG ayant conduit à l’adoption d’interfaces strictement différenciées par profil et à une refonte ergonomique complète du Centre des Alertes.', '3. Réunions de cadrage pédagogique :'),

          h2('2.2 Identification des acteurs et matrice fonctionnelle (6 profils distincts)'),
          p('L’analyse du domaine a conduit à identifier six acteurs métiers disposant chacun d’une interface dédiée, d’une barre de navigation propre et de droits strictement contrôlés :'),
          styledTable(
            ['Capacité fonctionnelle', 'ADMIN', 'GEST. STOCK', 'VENDEUR', 'GEST. CMD', 'FOURNISSEUR', 'CLIENT BTP'],
            [
              ['Supervision globale, rapports financiers & paramètres', 'Oui', 'Stocks/Inv.', 'Non', 'Non', 'Non', 'Non'],
              ['Gérer les utilisateurs & approuver les inscriptions', 'Oui', 'Non', 'Non', 'Non', 'Non', 'Non'],
              ['Ajouter & modifier des produits au catalogue', 'Oui', 'Oui', 'Oui', 'Non', 'Non', 'Non'],
              ['Supprimer / désactiver définitivement un produit', 'Oui', 'Non', 'Non', 'Non', 'Non', 'Non'],
              ['Enregistrer ventes caisse & éditer reçus comptoir', 'Oui', 'Non', 'Oui', 'Non', 'Non', 'Non'],
              ['Entrées, sorties, ajustements & transferts dépôts', 'Oui', 'Oui', 'Consultation', 'Non', 'Non', 'Non'],
              ['Configurer & acquitter le Centre des Alertes', 'Oui', 'Oui', 'Non', 'Consultation', 'Ses ruptures', 'Non'],
              ['Piloter les bons de commande fournisseurs', 'Oui', 'Oui', 'Non', 'Oui', 'Commandes reçues', 'Non'],
              ['Acheter en boutique & régler par Wave / Orange Money', 'Oui', 'Non', 'Encaissement', 'Encaissement', 'Suivi paiements', 'Oui'],
              ['Publier / traiter les avis clients et litiges', 'Modération', 'Non', 'Réponse client', 'Litiges CMD', 'Suivi litiges', 'Dépôt avis/litige'],
            ],
            [34, 11, 11, 11, 11, 11, 11]
          ),

          h2('2.3 Spécification des besoins fonctionnels'),
          bullet('Inscription publique avec mise en attente obligatoire (actif = false), authentification JWT + Refresh Token, déconnexion sécurisée et adaptation dynamique complète de l’interface (menus, couleurs, avatar et routes protégées) selon le profil connecté.', 'BF1 — Authentification et personnalisation par rôle :'),
          bullet('Création, modification, catégorisation par familles/sous-familles, téléversement photographique et génération de codes-barres EAN/QR Code par l’Administrateur, le Gestionnaire de Stock ainsi que le Vendeur Comptoir.', 'BF2 — Gestion collaborative du catalogue quincaillerie :'),
          bullet('Suivi précis des quantités par site (Magasin Principal Escale, Entrepôt Central Boutout, Magasin Marché Tilène), enregistrement des réceptions, sorties, régularisations d’inventaire et transferts inter-dépôts atomiques.', 'BF3 — Gestion des stocks multi-dépôts et mouvements :'),
          bullet('Interface d’encaissement rapide permettant au Vendeur de vérifier la disponibilité réelle, d’enregistrer les ventes (Espèces, Wave, Orange Money), de décrémenter instantanément le stock et d’imprimer le reçu numéroté.', 'BF4 — Caisse comptoir et facturation immédiate :'),
          bullet('Surveillance en temps réel des ruptures, stocks faibles et dates de péremption proches (peintures, colles, huiles), paramétrage personnalisé des seuils et canaux (In-App, Email, SMS +221) et registre d’audit des résolutions.', 'BF5 — Centre des Alertes intelligent :'),
          bullet('Émission et suivi complet des bons de commande fournisseurs (Brouillon, En attente, Validé, Reçu, Soldé, Litige), portail partenaire fournisseur, boutique client en ligne et module complet de gestion des avis et litiges.', 'BF6 — Approvisionnements, paiements mobiles et litiges :'),

          h2('2.4 Spécification des besoins non fonctionnels et contraintes'),
          bullet('Temps de réponse API inférieur à 100 ms sur les opérations courantes de lecture et de caisse ; chargement initial rapide grâce au bundling Vite et à la mise en cache intelligente TanStack Query.', 'Performance :'),
          bullet('Mots de passe chiffrés via Bcrypt (10 tours de salage), jetons JWT signés, en-têtes HTTP durcis par Helmet, validation stricte des schémas par Zod et filtrage RBAC côté client ET côté serveur.', 'Sécurité :'),
          bullet('Architecture modulaire découplée permettant l’ajout de nouveaux dépôts, de nouveaux rôles ou la migration instantanée du moteur SQLite vers PostgreSQL sans réécriture métier.', 'Évolutivité (Scalabilité) :'),
          bullet('Code source 100 % typé en TypeScript, structuré en packages clairs, documenté sous OpenAPI 3.0 et couvert par des tests automatisés reproductibles.', 'Maintenabilité :'),
          bullet('Interface responsive sans espace perdu ni chevauchement de grilles, s’adaptant automatiquement aux grands moniteurs (1920 px), ordinateurs portables (1366 px), tablettes (1024 px) et smartphones (390 px).', 'Ergonomie multi-supports :'),

          h2('2.5 User Stories et critères d’acceptation'),
          styledTable(
            ['ID', 'Acteur', 'User Story (« En tant que..., je veux..., afin de... »)', 'Critères d’acceptation vérifiables'],
            [
              ['US-01', 'Administrateur', 'Valider manuellement toute nouvelle inscription afin de contrôler strictement l’accès au système.', 'Tout compte inscrit naît avec actif=false ; login refusé (HTTP 403) tant que l’Admin ne l’active pas.'],
              ['US-02', 'Vendeur Comptoir', 'Ajouter directement un nouveau produit au catalogue depuis mon espace afin de référencer sans délai un nouvel arrivage.', 'Bouton « + Nouveau Produit » actif chez le Vendeur ; POST /api/produits renvoie HTTP 201 et initialise les dépôts.'],
              ['US-03', 'Vendeur Comptoir', 'Enregistrer une vente comptoir (Espèces, Wave, OM) afin de déduire automatiquement le stock et remettre un reçu.', 'Transaction ACID exécutée ; rejet HTTP 400 si stock insuffisant ; édition immédiate du ticket REC-XXXX.'],
              ['US-04', 'Gestionnaire Stock', 'Transférer des matériaux entre Boutout et Escale afin d’éviter toute rupture au magasin principal.', 'Débit du dépôt source et crédit du dépôt cible dans la même transaction SQL ; traçabilité Mouvement.'],
              ['US-05', 'Admin / Gestionnaire', 'Visualiser et paramétrer les alertes de seuil et de péremption sur un Centre des Alertes clair et structuré.', 'Affichage temps réel des 4 KPIs, photos produits, barres de seuil, formulaire de règle et historique d’audit.'],
              ['US-06', 'Gest. Commandes', 'Suivre le cycle complet des bons de commande et régler les fournisseurs afin de sécuriser la chaîne d’approvisionnement.', 'Transitions d’états contrôlées, génération PDF du bon et passage automatique du stock en réception.'],
              ['US-07', 'Fournisseur / Client', 'Accéder uniquement à mon portail dédié (produits fournis ou boutique d’achat Wave/OM) sans voir les menus internes.', 'Barre latérale dédiée (4 rubriques), routes internes protégées par ProtectedRoute et middleware RBAC.'],
            ],
            [9, 17, 38, 36]
          ),

          h2('2.6 Modélisation UML d’Analyse (Cas d’utilisation, Séquences, Activités, États-Transitions)'),

          h3('a) Diagramme Global des Cas d’Utilisation'),
          p('Le diagramme de cas d’utilisation ci-dessous synthétise le périmètre fonctionnel complet de StockPro Ziguinchor et met en évidence le partage maîtrisé des fonctionnalités entre les six acteurs métiers, notamment l’ajout et la mise à jour de produits ouverts à l’Administrateur, au Gestionnaire de Stock et au Vendeur Comptoir.'),
          ...figureBlock('diag_uasz_02_cas_utilisation.png', 'Figure 2 : Diagramme Global des Cas d’Utilisation UML (6 acteurs métiers).', 610, 430),

          h3('b) Diagrammes de Séquence Système et Métier'),
          p('Le premier diagramme de séquence détaille le déroulement d’une vente au comptoir initiée par le Vendeur : après vérification du solde disponible dans le dépôt, la déduction du stock et la création de l’écriture de mouvement sont encapsulées dans une transaction atomique suivie d’un contrôle immédiat du seuil d’alerte.'),
          ...figureBlock('diag_uasz_03_seq_vente_caisse.png', 'Figure 3 : Diagramme de Séquence — Enregistrement d’une vente comptoir ACID et détection d’alerte.', 610, 390),

          p('Le deuxième diagramme de séquence illustre l’ajout d’un nouveau produit par le Vendeur (ou le Gestionnaire) : le middleware d’authentification vérifie le jeton JWT, le garde RBAC valide l’appartenance au groupe autorisé (ADMIN, GESTIONNAIRE, VENDEUR), Zod contrôle les prix et désignations, puis Prisma crée l’article et initialise ses lignes de stock dans les dépôts.'),
          ...figureBlock('diag_uasz_04_seq_ajout_produit_vendeur.png', 'Figure 4 : Diagramme de Séquence — Ajout sécurisé d’un produit au catalogue par le Vendeur.', 610, 375),

          p('Le troisième diagramme de séquence formalise le protocole de sécurité à l’enrôlement : toute demande d’accès publique crée un profil verrouillé jusqu’à validation explicite par l’Administrateur.'),
          ...figureBlock('diag_uasz_05_seq_inscription_admin.png', 'Figure 5 : Diagramme de Séquence — Inscription publique et approbation par l’Administrateur.', 610, 365),

          h3('c) Diagramme d’Activités'),
          p('Le diagramme d’activités ci-dessous modélise l’enchaînement opérationnel complet au comptoir, intégrant les points de décision (existence préalable de l’article au catalogue, suffisance du stock physique et franchissement éventuel du seuil minimal déclenchant une alerte de réapprovisionnement).'),
          ...figureBlock('diag_uasz_06_activites_vente_stock.png', 'Figure 6 : Diagramme d’Activités UML du processus métier de vente, contrôle de stock et alerte.', 470, 480),

          h3('d) Diagramme d’États-Transitions'),
          p('Le diagramme d’états-transitions formalise le cycle de vie complet d’un Bon de Commande dans StockPro Ziguinchor, depuis sa création initiale en brouillon jusqu’à sa clôture comptable soldée, en prenant en compte les cas de réception logistique et de traitement d’éventuels litiges.'),
          ...figureBlock('diag_uasz_07_etats_transitions.png', 'Figure 7 : Diagramme d’États-Transitions UML du cycle de vie d’un Bon de Commande.', 610, 250),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 3 : CONCEPTION DU SYSTÈME — GÉNIE LOGICIEL (2-5 PAGES)
          // ───────────────────────────────────────────────────────────────────
          h1('3. Conception du système (Génie Logiciel)'),
          h2('3.1 Architecture logicielle et patrons de conception (Design Patterns)'),
          p('Pour répondre aux critères de modularité, de testabilité et de portabilité Cloud, StockPro Ziguinchor adopte une architecture 3-Tiers structurée en couches strictes et s’appuie sur cinq patrons de conception éprouvés du Génie Logiciel :'),
          bullet('Séparation nette entre la présentation (composants React), le routage/contrôle HTTP (routes Express), la logique métier (services d’alertes, Wave, PDF) et l’accès aux données (Prisma ORM).', '1. Architecture en Couches (Layered / MVC REST) :'),
          bullet('Chaque requête entrante traverse séquentiellement les maillons Helmet -> CORS -> authenticateJWT -> requireRole(...) -> Validation Zod -> Contrôleur -> errorHandler global.', '2. Chaîne de Responsabilité (Middleware Chain of Responsibility) :'),
          bullet('Instanciation unique partagée du client de connexion Prisma (globalThis.prismaGlobal) évitant la saturation des descripteurs SQLite/PostgreSQL lors des rechargements ou appels Serverless.', '3. Patron Singleton (PrismaClient Instance) :'),
          bullet('Encapsulation interchangeable des modes de règlement (Wave, Orange Money, Espèces) et des canaux de diffusion d’alertes (In-App, Email SMTP, SMS +221).', '4. Patron Stratégie (Strategy Pattern) :'),
          bullet('Distribution réactive de l’état d’authentification et des permissions métiers à travers toute l’arborescence React sans couplage fort entre composants.', '5. Context Provider & Custom Hooks (useAuth, useAlerts) :'),

          h2('3.2 Diagramme de Composants UML'),
          p('Le diagramme de composants détaille l’assemblage modulaire des briques logicielles côté navigateur (AuthProvider, Dashboards spécialisés, Centre des Alertes, client Axios/TanStack Query) et côté serveur (middlewares de sécurité, contrôleurs REST, planificateur Cron d’alertes, moteur documentaire PDF/Excel, documentation Swagger et connecteur Prisma ORM).'),
          ...figureBlock('diag_uasz_08_composants.png', 'Figure 8 : Diagramme de Composants UML de l’architecture Full-Stack StockPro Ziguinchor.', 610, 395),

          h2('3.3 Diagramme de Packages UML'),
          p('Le diagramme de packages illustre l’organisation physique et logique des répertoires du projet ainsi que les dépendances unidirectionnelles propres entre les sous-systèmes frontend et backend.'),
          ...figureBlock('diag_uasz_09_packages.png', 'Figure 9 : Diagramme de Packages UML illustrant la structuration modulaire du code source.', 610, 340),

          h2('3.4 Diagramme de Classes UML et Modèle Logique de Données (MLD)'),
          p('Le diagramme de classes conceptuel formalise les entités persistantes du système, leurs attributs fortement typés et leurs associations (notamment la table porteuse de données StockDepot résolvant la multiplicité N:M entre Produit et Depot, et LigneCommande entre BonCommande et Produit).'),
          ...figureBlock('diag_uasz_10_classes.png', 'Figure 10 : Diagramme de Classes UML conceptuel complet du système.', 615, 445),

          styledTable(
            ['Table Relationnelle', 'Clé Primaire (PK)', 'Clés Étrangères (FK)', 'Attributs métiers principaux & contraintes'],
            [
              ['User', 'id (CUID)', 'depotId -> Depot.id\nfournisseurId -> Fournisseur.id', 'prenom, nom, email (UNIQUE), telephone, passwordHash, role (6 valeurs), actif (Bool)'],
              ['Famille / SousFamille', 'id (CUID)', 'familleId -> Famille.id', 'nom (UNIQUE pour Famille), structuration hiérarchique du catalogue'],
              ['Produit', 'id (CUID)', 'familleId, sousFamilleId, fournisseurId', 'nom, codeBarres (UNIQUE), photo, prixAchat, prixVente, stockMin, datePeremption, actif'],
              ['Depot', 'id (CUID)', '—', 'nom (Magasin Escale, Entrepôt Boutout, Tilène), adresse'],
              ['StockDepot', 'id (CUID)', 'produitId -> Produit.id\ndepotId -> Depot.id', 'quantite (Int >= 0), contrainte UNIQUE composite (produitId, depotId)'],
              ['Mouvement', 'id (CUID)', 'produitId, depotId, userId', 'type (ENTREE, SORTIE, AJUSTEMENT, TRANSFERT), quantite, motif, createdAt'],
              ['Fournisseur', 'id (CUID)', '—', 'nom, contact, email, telephone (+221), adresse'],
              ['BonCommande', 'id (CUID)', 'fournisseurId -> Fournisseur.id', 'numero (UNIQUE), statut, montantTotal, notes, createdAt'],
              ['LigneCommande', 'id (CUID)', 'commandeId -> BonCommande.id\nproduitId -> Produit.id', 'quantite, prixUnitaire, sousTotal'],
              ['Paiement', 'id (CUID)', 'commandeId -> BonCommande.id', 'methode (WAVE, ORANGE_MONEY, ESPECES), statut, transactionRef, telephone'],
              ['Alerte / Historique', 'id (CUID)', 'produitId -> Produit.id', 'type (STOCK_MIN, PEREMPTION), seuil, joursAvant, notifEmail, notifSMS, active'],
              ['AvisClient / Litige', 'id (CUID)', 'produitId, userId', 'note (1-5), commentaire, reponseVendeur / reference, priorite, statut, solution'],
            ],
            [18, 15, 25, 42]
          ),

          h2('3.5 Diagramme d’Objets UML'),
          p('Pour concrétiser le diagramme de classes, le diagramme d’objets ci-dessous représente un instantané mémoire réel en cours d’exploitation à Ziguinchor : le vendeur Ousmane Fall (role = VENDEUR) vient d’enregistrer une sortie de 8 sacs de Ciment SOCOCIM 50 kg au Magasin Principal Escale, abaissant l’instance StockDepot à 12 unités (sous le seuil minimal fixé à 20), ce qui active immédiatement une instance Alerte de rupture imminente.'),
          ...figureBlock('diag_uasz_11_objets.png', 'Figure 11 : Diagramme d’Objets UML illustrant une instance concrète de vente et d’alerte.', 610, 305),

          h2('3.6 Diagramme de Déploiement Physique et Cloud Unifié'),
          p('Le diagramme de déploiement présente l’architecture cible unifiée : le bundle statique React compilé et l’API Express + Prisma Linux (moteur rhel-openssl-3.0.x sous Node.js 22 / conteneur Docker) sont déployés au sein d’une même unité Cloud sécurisée en HTTPS TLS 1.3, accessible simultanément depuis les postes de direction, la caisse comptoir et les smartphones des clients ou fournisseurs.'),
          ...figureBlock('diag_uasz_12_deploiement.png', 'Figure 12 : Diagramme de Déploiement UML de l’architecture Cloud Full-Stack unifiée.', 610, 370),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 4 : IMPLÉMENTATION ET TEST FONCTIONNEL (CAPTURES + TESTS)
          // ───────────────────────────────────────────────────────────────────
          h1('4. Implémentation et test fonctionnel'),
          h2('4.1 Outils et technologies utilisés'),
          styledTable(
            ['Catégorie', 'Outils et versions mises en œuvre', 'Rôle précis dans la réalisation'],
            [
              ['Environnement & Versioning', 'VS Code / JetBrains IDE, Git, GitHub, Docker Compose', 'Développement TypeScript, gestion de branches et conteneurisation multi-services.'],
              ['Technologies Frontend', 'React 18.2, TypeScript 5.3, Vite 5.4, TanStack Query v5, Recharts, Lucide React', 'Construction des 6 interfaces par rôle, graphiques analytiques, icônes vectorielles cohérentes et cache réactif.'],
              ['Technologies Backend', 'Node.js 22/24, Express 4.18, Prisma ORM 5.22, Zod, JWT, Bcryptjs, Multer', 'API REST sécurisée, contrôle RBAC, transactions SQLite/PostgreSQL et validation stricte des entrées.'],
              ['Édition & Documentation', 'PDFKit, ExcelJS, QRCode, Swagger UI Express (OpenAPI 3.0)', 'Génération des bons PDF, exports d’inventaire Excel, étiquettes QR et portail interactif /api-docs.'],
              ['Tests & Cloud', 'Vitest 1.6, Supertest, Esbuild, Vercel Build Output v3, Render Blueprint', 'Exécution des 26 tests unitaires/intégration et packaging Cloud Serverless unifié.'],
            ],
            [22, 34, 44]
          ),

          h2('4.2 Développement de la solution et description des algorithmes clés'),
          p('Deux algorithmes fondamentaux illustrent la robustesse métier implémentée côté serveur : (1) l’algorithme transactionnel de vente comptoir et de surveillance proactive des seuils, et (2) l’algorithme d’ajout collaboratif d’un nouveau produit avec initialisation automatique multi-dépôts ouvert aux rôles ADMIN, GESTIONNAIRE et VENDEUR.'),

          codeBox([
            '// Algorithme 1 : Vente comptoir atomique & déclenchement proactif d’alerte',
            'FONCTION EnregistrerVenteComptoir(utilisateur, depotId, produitId, quantite, modePaiement) :',
            '  VERIFIER utilisateur.role DANS [ADMIN, VENDEUR]',
            '  EXECUTER DANS prisma.$transaction(TX) :',
            '    stock <- TX.stockDepot.findUnique(produitId, depotId)',
            '    SI stock == NULL OU stock.quantite < quantite ALORS',
            '      LEVER ErreurMetier(400, "Stock insuffisant dans le dépôt sélectionné") // Rollback auto',
            '    FIN SI',
            '    nouveauSolde <- stock.quantite - quantite',
            '    TX.stockDepot.update({ quantite: nouveauSolde })',
            '    recu <- "REC-" + DateCourante() + "-" + Aleatoire(4)',
            '    TX.mouvement.create({ type: "SORTIE", quantite, motif: "Vente " + modePaiement, userId: utilisateur.id })',
            '    SI nouveauSolde <= produit.stockMin ALORS',
            '      AlerteService.declencherAlerteSeuil(TX, produit, nouveauSolde)',
            '    FIN SI',
            '  RETOURNER HTTP 201 { ticket: recu, stockRestant: nouveauSolde }',
          ]),

          p('De même, lors de la création d’un produit par l’Administrateur, le Gestionnaire ou le Vendeur, l’algorithme génère automatiquement un code-barres EAN-13 valide s’il n’est pas fourni, vérifie son unicité et prépare les entrées de stock initiales sur les dépôts actifs :'),

          codeBox([
            '// Algorithme 2 : Création sécurisée de produit (Admin, Gestionnaire & Vendeur)',
            'ROUTE POST /api/produits [authenticateJWT, requireRole("ADMIN", "GESTIONNAIRE", "VENDEUR")] :',
            '  donnees <- createProduitSchema.safeParse(req.body) // Validation Zod (prix > 0, nom requis)',
            '  SI NON donnees.success ALORS RETOURNER HTTP 400 (erreurs detaillees)',
            '  codeEAN <- donnees.codeBarres OU ("604" + Horodatage9Chiffres())',
            '  SI prisma.produit.findUnique({ codeBarres: codeEAN }) EXISTE ALORS RETOURNER HTTP 409',
            '  produit <- prisma.produit.create({ ...donnees, codeBarres: codeEAN })',
            '  POUR CHAQUE depot DANS prisma.depot.findMany() FAIRE :',
            '    prisma.stockDepot.upsert({ produitId: produit.id, depotId: depot.id, create: { quantite: 10 } })',
            '  FIN POUR',
            '  RETOURNER HTTP 201 { produit }',
          ]),

          h2('4.3 Gestion des exceptions et sécurité défensive'),
          bullet('Chaque route valide le corps et les paramètres HTTP via Zod. Toute donnée malformée (prix négatif, champ requis vide, email invalide) est interceptée avant l’accès base de données avec un code HTTP 400 explicite.', 'Validation préventive (HTTP 400) :'),
          bullet('En l’absence de jeton valide, le middleware authenticateJWT renvoie HTTP 401 ; si le rôle du jeton ne figure pas dans requireRole(...), une réponse HTTP 403 (« Accès refusé : privilèges insuffisants ») bloque immédiatement l’action.', 'Exceptions d’authentification et d’autorisation (HTTP 401 / 403) :'),
          bullet('Les doublons de codes-barres ou d’adresses email lèvent un statut HTTP 409 (Conflit), tandis qu’un middleware global errorHandler capture toute erreur imprévue côté serveur et qu’un composant React ErrorBoundary protège le rendu visuel côté client.', 'Gestion des conflits et résilience globale (HTTP 409 / 500) :'),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // 4.4 CAPTURES ET EXPLICATION DE CHAQUE INTERFACE DE L'APPLICATION
          // ───────────────────────────────────────────────────────────────────
          h2('4.4 Captures d’écran et explication détaillée de chaque interface'),
          p('Cette section présente l’ensemble des interfaces réelles de StockPro Ziguinchor en fonctionnement, illustrant d’une part la séparation visuelle et fonctionnelle complète des six espaces métiers, et d’autre part la refonte ergonomique moderne sans espace perdu sur l’ensemble des modules.'),

          h3('1. Page d’Authentification, d’Inscription et de Sélection Multi-Profils (/login)'),
          ...figureBlock('uasz_ui_01_login.png', 'Figure 13 : Portail d’authentification, demande d’inscription et accès aux 6 profils métiers.', 605, 365),
          pLead('Explication de l’interface :', 'Ce portail constitue le point d’entrée sécurisé de la plateforme. Il propose deux onglets : « Connexion » (email et mot de passe vérifiés via Bcrypt avec émission de jetons JWT) et « Demande d’accès / Inscription » permettant à un nouvel acteur (Vendeur, Gestionnaire, Fournisseur ou Client) de soumettre son dossier, qui restera bloqué tant que l’Administrateur ne l’aura pas validé. Les raccourcis de démonstration permettent également au jury de tester en un clic chacun des 6 espaces métiers.'),

          h3('2. Interface Administrateur — Tableau de Bord Exécutif (Direction & Supervision)'),
          ...figureBlock('uasz_ui_02_admin_dashboard.png', 'Figure 14 : Interface dédiée Administrateur (Aminata Diallo) — Supervision globale sans espace perdu.', 605, 365),
          pLead('Explication de l’interface :', 'Propre au rôle ADMIN, cette interface arbore l’identité visuelle Rose Poudré (« Direction & Supervision ») et donne accès aux 15 rubriques complètes dans la barre latérale. Elle réunit une bannière d’accueil avec création directe de produit, 4 indicateurs clés (248 produits, disponibles, ruptures, chiffre d’affaires mensuel en FCFA), les courbes d’évolution du chiffre d’affaires, la répartition par catégorie, le palmarès des meilleures ventes, le flux d’alertes en direct et la carte d’inventaire QR Code.'),

          h3('3. Centre des Alertes Refondu (/alertes) — Design Féminin Premium & Pilotage Proactif'),
          ...figureBlock('uasz_ui_03_centre_alertes.png', 'Figure 15 : Centre des Alertes entièrement refondu (palette féminine premium, photos réelles, règles et audit).', 605, 365),
          pLead('Explication de l’interface :', 'Entièrement repensée selon les standards SaaS professionnels (palette Rose Poudré #E8A5BD, Blanc Ivoire #FFFCFD, Mauve Doux #E9E1F5, Bleu Nuit #202747 et Vert Doux #DDF4E8, icônes vectorielles Lucide React uniformes), cette page s’organise en quatre blocs sans aucun espace vide : (1) un en-tête compact avec navigation rapide, (2) 4 cartes statistiques (Alertes actives, Stock faible, Ruptures, Péremptions proches), (3) une colonne gauche listant les alertes actives avec photographies réelles de quincaillerie (Ciment SOCOCIM, Tuyaux PVC, Peinture vinyle, Huile moteur), jauges de seuil et boutons d’action (« Voir produit », « Réappro », « Acquitter »), face à une colonne droite dédiée au paramétrage des règles et canaux Email/SMS, suivies en bas du registre d’historique des incidents résolus.'),

          h3('4. Interface Vendeur Comptoir — Tableau de Bord Caisse & Ajout de Produits'),
          ...figureBlock('uasz_ui_04_vendeur_dashboard.png', 'Figure 16 : Interface dédiée Vendeur Comptoir (Ousmane Fall — Thème Émeraude, Caisse & Ajout Produit).', 605, 365),
          pLead('Explication de l’interface :', 'Lorsqu’un vendeur (vendeur@stockpro.sn) se connecte, l’interface bascule entièrement sur son univers métier Émeraude (« Espace Vendeur & Caisse ») épuré à 6 rubriques ciblées (les menus d’administration, d’utilisateurs ou de paramètres système disparaissent totalement). Conformément à l’évolution fonctionnelle demandée, le Vendeur dispose désormais du bouton « + Ajouter un Produit / + Nouveau Produit » à la fois dans sa barre latérale, dans la barre supérieure et sur son tableau de bord à côté du bouton « Nouvelle Vente / Caisse ».'),

          h3('5. Interface Vendeur — Catalogue Produits & Création d’un Nouvel Article'),
          ...figureBlock('uasz_ui_05_vendeur_produits.png', 'Figure 17 : Catalogue vu depuis l’espace Vendeur avec boutons « + Nouveau Produit », « Modifier » et « Vendre ».', 605, 365),
          pLead('Explication de l’interface :', 'Sur la vue Catalogue du Vendeur, chaque carte produit affiche la photographie réelle du matériau, sa famille, son seuil minimal, son badge de stock en direct et son prix en FCFA, accompagnés des actions propres au vendeur : génération d’étiquette QR rayon, modification de fiche et bouton vert « Vendre » (tandis que le bouton de suppression définitive reste strictement masqué et réservé à l’Administrateur).'),

          ...figureBlock('uasz_ui_06_vendeur_modal_ajout.png', 'Figure 18 : Modale de création d’un nouveau produit ouverte directement par le Vendeur Comptoir.', 605, 365),
          pLead('Explication de l’interface :', 'En cliquant sur « + Nouveau Produit », le Vendeur accède au formulaire complet d’enregistrement d’article : saisie de la désignation, génération automatique en un clic du code-barres EAN (préfixe 604), choix de la famille et du fournisseur, saisie des prix d’achat et de vente en FCFA, définition du seuil d’alerte, date éventuelle de péremption et import de photo avec prévisualisation instantanée.'),

          h3('6. Module Ventes & Caisse Enregistreuse (/ventes)'),
          ...figureBlock('uasz_ui_07_vendeur_ventes.png', 'Figure 19 : Interface de gestion des ventes comptoir, encaissements Wave/OM/Espèces et édition de reçus.', 605, 365),
          pLead('Explication de l’interface :', 'Ce module récapitule le chiffre d’affaires encaissé au comptoir, le nombre de transactions par canal (Espèces, Wave, Orange Money) et l’historique horodaté des tickets émis, tout en permettant de saisir une nouvelle vente rapide déduisant automatiquement les quantités en base.'),

          h3('7. Interface Gestionnaire de Stock — Pilotage Logistique & Entrepôts'),
          ...figureBlock('uasz_ui_08_gestionnaire_dashboard.png', 'Figure 20 : Interface dédiée Gestionnaire de Stock (Fatou Sow — Thème Bleu Royal & 10 rubriques logistiques).', 605, 365),
          pLead('Explication de l’interface :', 'Identifiée par sa charte Bleu Royal (« Espace Gestionnaire Stock ») et son avatar à initiales « FS », l’interface du Gestionnaire de Stock regroupe les 10 rubriques logistiques : pilotage global des unités stockées, raccourcis vers les réceptions fournisseurs, ajustements d’inventaire, surveillance prioritaire des articles sous seuil et état opérationnel des trois sites de stockage de Ziguinchor (Magasin Principal Escale, Entrepôt Central Boutout et Magasin Marché Tilène).'),

          h3('8. État Global des Stocks, Mouvements et Catégories de Quincaillerie'),
          ...figureBlock('uasz_ui_09_stock_depots.png', 'Figure 21 : Vue consolidée des niveaux de stock multi-dépôts et valorisation d’inventaire (/stock).', 605, 365),
          pLead('Explication de l’interface :', 'La page État des Stocks offre une visibilité tabulaire et filtrable sur la répartition exacte de chaque matériau par entrepôt, la valorisation financière au prix d’achat/vente et l’écart par rapport au seuil critique.'),

          ...figureBlock('uasz_ui_10_mouvements.png', 'Figure 22 : Journal d’audit des mouvements de stock (Entrées, Sorties, Ajustements et Transferts).', 605, 365),
          pLead('Explication de l’interface :', 'Chaque flux physique (réception fournisseur, sortie vente caisse, régularisation d’inventaire ou transfert inter-dépôts) est tracé de façon immuable dans ce journal avec la date, l’opérateur responsable, le dépôt concerné et le motif.'),

          ...figureBlock('uasz_ui_11_categories.png', 'Figure 23 : Structuration du catalogue par familles et sous-familles de matériaux (/categories).', 605, 365),
          pLead('Explication de l’interface :', 'Ce module structure l’offre de la quincaillerie en grandes familles métiers (Matériaux de construction, Plomberie & Sanitaire, Électricité, Peinture & Étanchéité, Outillage, Fixations) avec comptage dynamique des références et volumes stockés.'),

          h3('9. Interface Gestionnaire des Commandes — Centrale d’Achats & Approvisionnements'),
          ...figureBlock('uasz_ui_12_commandes_dashboard.png', 'Figure 24 : Interface dédiée Gestionnaire des Commandes (Amadou Ba — Thème Violet & Tour de contrôle CMD).', 605, 365),
          pLead('Explication de l’interface :', 'Doté d’une identité Violette (« Centrale des Commandes ») et d’un menu ciblé sur 6 rubriques d’approvisionnement, cet espace permet au Gestionnaire des Commandes de piloter les commandes en attente de validation, en cours de préparation, livrées et soldées sans interférer avec la caisse comptoir.'),

          ...figureBlock('uasz_ui_13_bons_commande.png', 'Figure 25 : Gestion détaillée des Bons de Commande fournisseurs, réception et export PDF (/commandes).', 605, 365),
          pLead('Explication de l’interface :', 'Permet de créer des bons de commande multi-lignes vers les fournisseurs agréés, de télécharger le bon officiel au format PDF, de déclencher l’incrémentation automatique du stock à la réception (statut RECU) et d’enregistrer le règlement Wave ou Orange Money.'),

          h3('10. Interface Fournisseur Partenaire — Portail B2B Exclusif'),
          ...figureBlock('uasz_ui_14_fournisseur_dashboard.png', 'Figure 26 : Interface dédiée Fournisseur Partenaire (Africaine de Plomberie / Partenaires Agréés — Thème Ambre).', 605, 365),
          pLead('Explication de l’interface :', 'Conçu pour les industriels et grossistes partenaires (tels qu’Africaine de Plomberie et Tubes PVC ou SOCOCIM Industries), ce portail Ambre (« Portail Fournisseur ») réduit la barre latérale à 4 menus strictement B2B. Le fournisseur consulte en temps réel l’écoulement de ses propres articles déposés à Ziguinchor, repère immédiatement les ruptures ou stocks bas afin d’anticiper ses livraisons et suit ses bons de commande reçus, sans aucun accès aux données concurrentes.'),

          h3('11. Interface Client BTP — Boutique en Ligne & Paiement Mobile Wave / Orange Money'),
          ...figureBlock('uasz_ui_15_client_dashboard.png', 'Figure 27 : Interface dédiée Client BTP (Cheikh Tidiane Sène — Thème Bleu Océan & Boutique Express).', 605, 365),
          pLead('Explication de l’interface :', 'Destinée aux entrepreneurs de chantiers et clients particuliers, la Boutique Client BTP propose une interface Bleu Océan conviviale limitée à 4 rubriques commerciales : commande rapide de matériaux, consultation des tarifs publics et disponibilités en direct, règlement mobile sécurisé par Wave ou Orange Money (+221) et suivi des achats réalisés.'),

          h3('12. Avis Clients, Modération & Gestion des Litiges (/litiges-avis)'),
          ...figureBlock('uasz_ui_16_avis_litiges.png', 'Figure 28 : Module intégré de suivi de la satisfaction client, réponses vendeur et résolution des litiges.', 605, 365),
          pLead('Explication de l’interface :', 'Ce module renforce la qualité de service : les clients notent les produits achetés, les vendeurs apportent des réponses commerciales, et les gestionnaires/administrateurs instruisent les dossiers de litiges (écart de livraison, produit endommagé, réclamation paiement) jusqu’à décision et clôture.'),

          h3('13. Gestion des Utilisateurs, Paramètres Système & Documentation Swagger OpenAPI'),
          ...figureBlock('uasz_ui_17_admin_utilisateurs.png', 'Figure 29 : Administration des comptes utilisateurs, attribution des 6 rôles et validation d’accès (/utilisateurs).', 605, 365),
          pLead('Explication de l’interface :', 'Strictement réservée au rôle ADMIN, cette vue centralise tous les comptes collaborateurs, partenaires et clients, permet d’activer en un clic les nouvelles inscriptions en attente, d’attribuer les rôles métiers et de consulter la fiche détaillée des achats par utilisateur.'),

          ...figureBlock('uasz_ui_18_parametres.png', 'Figure 30 : Paramètres généraux de la quincaillerie, QR Code officiel, règles d’alertes et passerelles Wave/OM.', 605, 365),
          pLead('Explication de l’interface :', 'Organisée en quatre onglets (Profil de la quincaillerie & QR Code établissement téléchargeable, Règles globales d’alertes, Passerelles Mobile Money Wave & Orange Money Sénégal, Sécurité & Sauvegardes), cette interface permet à la direction de configurer l’ensemble de la plateforme.'),

          ...figureBlock('uasz_ui_19_swagger_api.png', 'Figure 31 : Portail interactif de documentation technique OpenAPI 3.0 / Swagger UI (/api-docs).', 605, 365),
          pLead('Explication de l’interface :', 'Générée à partir du contrat formel openapi.yaml, l’interface Swagger documente chaque route REST, les schémas JSON de requête/réponse et l’authentification Bearer JWT, facilitant les tests d’intégration et l’audit technique.'),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // 4.5 TESTS UNITAIRES, D'INTÉGRATION ET FONCTIONNELS
          // ───────────────────────────────────────────────────────────────────
          h2('4.5 Tests unitaires, d’intégration automatisés et validation fonctionnelle'),
          p('La validation logicielle de StockPro Ziguinchor repose sur un double dispositif : (1) une suite de tests automatisés exécutée avec Vitest et Supertest sur le code Backend TypeScript, et (2) une campagne complète de tests fonctionnels de bout en bout couvrant les six interfaces métiers.'),

          h3('a) Résultats des tests unitaires et d’intégration automatisés (Vitest & Supertest)'),
          styledTable(
            ['Fichier de suite de tests', 'Nature des vérifications automatisées', 'Tests réussis', 'Résultat'],
            [
              ['tests/unit/alerteService.test.ts', 'Détection unitaire des seuils minimums, péremptions proches et sélection des canaux Email/SMS.', '3 / 3', 'PASSÉ (100%)'],
              ['tests/unit/waveService.test.ts', 'Génération de session Wave Checkout, validation téléphone +221, signature webhook et gestion d’erreurs.', '6 / 6', 'PASSÉ (100%)'],
              ['tests/integration/auth.test.ts', 'Connexion JWT valide (200), rejet mot de passe erroné (401), blocage compte inactif (403) et profil /auth/me.', '6 / 6', 'PASSÉ (100%)'],
              ['tests/integration/produits.test.ts', 'Lecture catalogue, création autorisée pour ADMIN (201) et VENDEUR (201), rejet strict client USER (403), validation Zod (400).', '6 / 6', 'PASSÉ (100%)'],
              ['tests/integration/mouvements.test.ts', 'Entrée de stock (201), sortie valide (201), rejet stock insuffisant (400), validation schéma et protection 401.', '5 / 5', 'PASSÉ (100%)'],
              ['TOTAL SUITE AUTOMATISÉE', '5 suites complètes exécutées sans aucune régression', '26 / 26', 'PASSÉ (100%)'],
            ],
            [28, 44, 14, 14]
          ),

          h3('b) Matrice des tests fonctionnels multi-profils exécutés'),
          styledTable(
            ['ID', 'Cas de test fonctionnel', 'Profil / Entrée', 'Résultat attendu', 'Résultat observé', 'Statut'],
            [
              ['T01', 'Authentification & interface Admin', 'admin@stockpro.sn', 'Menu Rose Poudré 15 rubriques & Dashboard Admin', 'Interface Admin chargée, 15 menus actifs', 'SUCCÈS'],
              ['T02', 'Authentification & interface Vendeur', 'vendeur@stockpro.sn', 'Menu Émeraude 6 rubriques & Caisse Comptoir', 'Espace Vendeur isolé, menus Admin masqués', 'SUCCÈS'],
              ['T03', 'Ajout de produit par le Vendeur', 'VENDEUR -> + Nouveau Produit', 'Création HTTP 201 & initialisation multi-dépôts', 'Produit créé et visible immédiatement au catalogue', 'SUCCÈS'],
              ['T04', 'Sécurité RBAC création produit', 'Client USER -> POST /api/produits', 'Blocage HTTP 403 Privilèges insuffisants', 'Requête rejetée en 2 ms avec statut HTTP 403', 'SUCCÈS'],
              ['T05', 'Vente comptoir nominale ACID', 'Vendeur : 5 sacs Ciment (Espèces)', 'Déduction immédiate du stock & ticket REC-XXXX', 'Stock décrémenté atomiquement et reçu généré', 'SUCCÈS'],
              ['T06', 'Protection contre stock négatif', 'Quantité demandée > stock dépôt', 'Annulation transaction (Rollback) & HTTP 400', 'Stock inchangé en base, message d’alerte clair', 'SUCCÈS'],
              ['T07', 'Interface Gestionnaire de Stock', 'gestionnaire@stockpro.sn', 'Menu Bleu Royal 10 rubriques & pilotage dépôts', 'Espace logistique affiché avec stocks réels', 'SUCCÈS'],
              ['T08', 'Transfert inter-dépôts atomique', 'Boutout -> Magasin Escale (20 u.)', 'Débit source & crédit destination simultanés', 'Soldes mis à jour et mouvement TRANSFERT tracé', 'SUCCÈS'],
              ['T09', 'Centre des Alertes & Acquittement', '/alertes (Ruptures & Péremptions)', 'Affichage 4 KPIs, photos réelles, règle & acquittement', 'Règle enregistrée et alerte acquittée en direct', 'SUCCÈS'],
              ['T10', 'Interface Gest. des Commandes', 'commandes@stockpro.sn', 'Menu Violet 6 rubriques & suivi bons commande', 'Centrale commandes active, export PDF valide', 'SUCCÈS'],
              ['T11', 'Portail Fournisseur Partenaire', 'fournisseur@sococim.sn', 'Menu Ambre 4 rubriques & produits partenaires', 'Isolation stricte sur les articles du fournisseur', 'SUCCÈS'],
              ['T12', 'Boutique Client & Paiement Wave/OM', 'client@gmail.com (+221 77...)', 'Menu Bleu Océan & validation paiement mobile', 'Commande enregistrée et règlement Wave/OM validé', 'SUCCÈS'],
              ['T13', 'Inscription & blocage avant validation', 'Nouveau compte sur /login', 'Création actif=false, connexion refusée avant Admin', 'Compte bloqué (403) puis autorisé après activation', 'SUCCÈS'],
              ['T14', 'Rendu Responsive multi-écrans', '1920px, 1366px, 1024px, 390px', 'Aucun chevauchement ni espace vide parasite', 'Grilles 4->2x2->1 fluides et tiroir mobile propre', 'SUCCÈS'],
            ],
            [7, 22, 19, 22, 20, 10]
          ),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 5 : CONCLUSION (1 - 2 PAGES)
          // ───────────────────────────────────────────────────────────────────
          h1('5. Conclusion'),
          h2('5.1 Bilan du projet'),
          p('Ce projet opérationnel de fin de cycle Licence en Ingénierie Informatique nous a permis de concevoir, réaliser, tester et préparer pour le Cloud la plateforme complète « StockPro Ziguinchor », répondant concrètement aux problématiques de gestion multi-dépôts des quincailleries de Casamance. Sur le plan fonctionnel, tous les objectifs fixés ont été atteints et dépassés : six espaces métiers entièrement distincts (Administrateur, Gestionnaire de Stock, Vendeur Comptoir avec capacité d’ajout de produits, Gestionnaire des Commandes, Fournisseur Partenaire et Client BTP), synchronisation transactionnelle ACID entre la caisse et les dépôts, Centre des Alertes refondu avec une ergonomie professionnelle haut de gamme, prise en charge des paiements mobiles Wave et Orange Money, gestion des avis/litiges et documentation OpenAPI 3.0.'),
          p('Sur le plan académique et humain, ce travail en binôme sous la direction de M. NIANG a consolidé notre maîtrise de l’ensemble du cycle de vie du Génie Logiciel : analyse orientée objet UML complète, architecture TypeScript Full-Stack, sécurité RBAC, automatisation des tests unitaires et d’intégration (26/26 tests réussis) et packaging Cloud unifié.'),

          h2('5.2 Difficultés rencontrées et solutions apportées'),
          bullet('Garantir l’absence totale de stock négatif lors de ventes rapprochées tout en initialisant proprement les stocks multi-dépôts à la création d’un produit. Solution : utilisation systématique des transactions atomiques Prisma ($transaction) et d’opérations upsert sur la table associative StockDepot.', '1. Cohérence transactionnelle multi-dépôts :'),
          bullet('Éviter qu’une même barre latérale ou un même écran générique ne s’affiche pour tous les utilisateurs, et éliminer les débordements visuels sur écrans d’ordinateurs portables (1366 px) ou smartphones. Solution : refonte complète du gestionnaire de session useAuth et de la navigation dynamique par rôle, associée à un système de grilles CSS responsives adaptatives.', '2. Personnalisation stricte par rôle et ergonomie multi-écrans :'),
          bullet('Unifier le Frontend React et l’API Express + SQLite dans une seule unité déployable dans le Cloud sans dépendre d’un tunnel local sur le poste développeur. Solution : mise en place d’un serveur Express monolithique servant le build statique ainsi que d’un pipeline Serverless Node 22 embarquant les binaires Prisma Linux.', '3. Packaging Cloud Full-Stack unifié :'),

          h2('5.3 Perspectives d’évolution'),
          bullet('Raccordement direct aux clés API marchandes de production Wave Business et Sonatel Orange Money WebPay dès l’immatriculation commerciale d’une quincaillerie pilote à Ziguinchor, accompagné d’une bascule PostgreSQL managée.', '1. Connexion aux API marchandes financières de production :'),
          bullet('Ajout d’un mode Progressive Web App (PWA) avec synchronisation différée sur IndexedDB afin de permettre au vendeur comptoir de continuer à encaisser même lors d’une coupure temporaire d’électricité ou de réseau internet.', '2. Mode hors-ligne résilient (Offline-First) :'),
          bullet('Exploitation de l’historique des mouvements saisonniers (saison sèche à forte activité BTP vs hivernage en Casamance) par un module d’apprentissage automatique anticipant automatiquement les quantités optimales de commande fournisseur.', '3. Prévision intelligente de la demande saisonnière :'),

          h2('Bibliographie et Webographie'),
          bullet('Pressman, R. S., & Maxim, B. R. (2020). Software Engineering: A Practitioner’s Approach (9th ed.). McGraw-Hill Education.'),
          bullet('Martin, R. C. (2018). Clean Architecture: A Craftsman’s Guide to Software Structure and Design. Prentice Hall.'),
          bullet('Audibert, L. (2019). UML 2 : De l’apprentissage à la pratique. Éditions Ellipses.'),
          bullet('Canevas officiel de rédaction des Projets Opérationnels et Rapports de Stage — Département Informatique, UFR des Sciences et Technologies, Université Assane Seck de Ziguinchor (UASZ), 2025-2026.'),
          bullet('Documentation officielle React 18 & TypeScript — https://react.dev/ & https://www.typescriptlang.org/docs/'),
          bullet('Documentation officielle Prisma ORM & Vitest — https://www.prisma.io/docs/ & https://vitest.dev/'),
          bullet('Spécification OpenAPI 3.0 / Swagger — https://swagger.io/specification/'),
        ],
      },
    ],
  });

  const buffer = await Packer.toBuffer(doc);
  for (const outPath of OUTPUT_PATHS) {
    try {
      fs.mkdirSync(path.dirname(outPath), { recursive: true });
      fs.writeFileSync(outPath, buffer);
      console.log(`Saved report (${Math.round(buffer.length / 1024)} KB) -> ${outPath}`);
    } catch (err) {
      console.warn(`Could not write to ${outPath}:`, err.message);
    }
  }
  console.log('OFFICIAL UASZ FINAL REPORT GENERATED SUCCESSFULLY!');
}

generateReport().catch((err) => {
  console.error(err);
  process.exit(1);
});
