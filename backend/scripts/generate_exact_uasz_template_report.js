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
  HeightRule,
  PageNumberFormat,
} = require('docx');

const CAPTURES_DIR = 'C:\\Users\\user\\.gemini\\antigravity\\brain\\cb530461-57ab-4f21-a95a-a1bdd799d3dd\\captures';
const UASZ_LOGO_PATH = path.join(__dirname, 'temp_docx_extract', 'word', 'media', 'image1.jpeg');

const OUTPUT_PATHS = [
  'C:\\Users\\user\\Desktop\\Rapport_Projet_UASZ_Conforme_Modele_Officiel.docx',
  'C:\\Users\\user\\Downloads\\Rapport_Projet_UASZ_Conforme_Modele_Officiel.docx',
  'C:\\Users\\user\\Desktop\\Rapport_UASZ_StockPro_Complet_Diagrammes_et_Captures.docx',
  'C:\\Users\\user\\Downloads\\Rapport_UASZ_StockPro_Complet_Diagrammes_et_Captures.docx',
  'C:\\Users\\user\\.gemini\\antigravity\\scratch\\stockpro-ziguinchor\\Rapport_Stage_UASZ_StockPro_Ziguinchor.docx',
  'C:\\Users\\user\\.gemini\\antigravity\\brain\\cb530461-57ab-4f21-a95a-a1bdd799d3dd\\Rapport_Projet_UASZ_Conforme_Modele_Officiel.docx',
];

// ═══════════════════════════════════════════════════════════════════════════
// FORMAT OFFICIEL EXACT DU MODÈLE UASZ (Template_de_projet_tutore.docx)
// Police : Times New Roman | Taille corps : 12 pt (sz=24) | Interligne : 1,5 (360)
// Marges : 2,5 cm (1417 twips) | Couleur texte : Noir académique (#0F1115)
// ═══════════════════════════════════════════════════════════════════════════

const FONT = 'Times New Roman';
const COLOR_TEXT = '0F1115';

function h1(text) {
  return new Paragraph({
    children: [new TextRun({ text, bold: true, size: 28, color: COLOR_TEXT, font: FONT })],
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 240, after: 140, line: 360 },
    border: {
      bottom: { color: '000000', space: 4, style: BorderStyle.SINGLE, size: 6 },
    },
  });
}

function h2(text) {
  return new Paragraph({
    children: [new TextRun({ text, bold: true, size: 26, color: COLOR_TEXT, font: FONT })],
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 180, after: 90, line: 340 },
  });
}

function h3(text) {
  return new Paragraph({
    children: [new TextRun({ text, bold: true, italics: true, size: 24, color: COLOR_TEXT, font: FONT })],
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 140, after: 70, line: 320 },
  });
}

function p(text, bold = false, lineSpacing = 360) {
  return new Paragraph({
    children: [new TextRun({ text, bold, size: 24, color: COLOR_TEXT, font: FONT })],
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 100, line: lineSpacing },
  });
}

function pLead(prefix, text, lineSpacing = 360) {
  return new Paragraph({
    children: [
      new TextRun({ text: prefix + ' ', bold: true, size: 24, color: COLOR_TEXT, font: FONT }),
      new TextRun({ text, size: 24, color: COLOR_TEXT, font: FONT }),
    ],
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 100, line: lineSpacing },
  });
}

function bullet(text, boldPrefix = '', lineSpacing = 340) {
  const children = [];
  if (boldPrefix) {
    children.push(new TextRun({ text: boldPrefix + ' ', bold: true, size: 24, color: COLOR_TEXT, font: FONT }));
  }
  children.push(new TextRun({ text, size: 24, color: COLOR_TEXT, font: FONT }));
  return new Paragraph({
    children,
    bullet: { level: 0 },
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 70, line: lineSpacing },
  });
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

// Tableau académique sobre conforme aux mémoires UASZ (bordures noires fines, en-tête gris très clair)
function academicTable(headers, rows, colWidthsPercent = null, fontSizeHalfPt = 21) {
  const borderSpec = { style: BorderStyle.SINGLE, size: 4, color: '000000' };
  const cellBorders = { top: borderSpec, bottom: borderSpec, left: borderSpec, right: borderSpec };

  const tableRows = [
    new TableRow({
      tableHeader: true,
      children: headers.map((h, idx) =>
        new TableCell({
          width: colWidthsPercent ? { size: colWidthsPercent[idx], type: WidthType.PERCENTAGE } : undefined,
          shading: { fill: 'EAECEF', type: ShadingType.CLEAR, color: 'auto' },
          borders: cellBorders,
          verticalAlign: VerticalAlign.CENTER,
          margins: { top: 70, bottom: 70, left: 90, right: 90 },
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { line: 260 },
              children: [new TextRun({ text: h, bold: true, color: COLOR_TEXT, size: fontSizeHalfPt + 1, font: FONT })],
            }),
          ],
        })
      ),
    }),
  ];

  rows.forEach((row) => {
    tableRows.push(
      new TableRow({
        children: row.map((cellText, cIdx) =>
          new TableCell({
            width: colWidthsPercent ? { size: colWidthsPercent[cIdx], type: WidthType.PERCENTAGE } : undefined,
            borders: cellBorders,
            verticalAlign: VerticalAlign.CENTER,
            margins: { top: 60, bottom: 60, left: 85, right: 85 },
            children: [
              new Paragraph({
                alignment: AlignmentType.LEFT,
                spacing: { line: 250 },
                children: [
                  new TextRun({
                    text: String(cellText ?? ''),
                    bold: cIdx === 0,
                    color: COLOR_TEXT,
                    size: fontSizeHalfPt,
                    font: FONT,
                  }),
                ],
              }),
            ],
          })
        ),
      })
    );
  });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: tableRows,
    margins: { top: 80, bottom: 110 },
  });
}

function fig(fileName, caption, width = 575, height = 340) {
  const filePath = path.join(CAPTURES_DIR, fileName);
  if (!fs.existsSync(filePath)) {
    return [
      new Paragraph({
        alignment: AlignmentType.CENTER,
        children: [new TextRun({ text: `[Figure : ${caption}]`, italics: true, size: 22, font: FONT })],
      }),
    ];
  }
  const imgBuffer = fs.readFileSync(filePath);
  return [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 70, after: 40 },
      children: [
        new ImageRun({
          data: imgBuffer,
          type: 'png',
          transformation: { width, height },
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { after: 100 },
      children: [
        new TextRun({
          text: caption,
          italics: true,
          bold: true,
          size: 21,
          color: COLOR_TEXT,
          font: FONT,
        }),
      ],
    }),
  ];
}

// Deux figures côte à côte sur 2 colonnes pour respecter strictement le quota de pages des chapitres tout en intégrant tous les diagrammes/captures clés
function twoFigsRow(f1, cap1, w1, h1, f2, cap2, w2, h2) {
  const p1 = path.join(CAPTURES_DIR, f1);
  const p2 = path.join(CAPTURES_DIR, f2);
  const noBorder = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const borders = { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder };

  const makeCell = (fp, cap, w, h) =>
    new TableCell({
      width: { size: 50, type: WidthType.PERCENTAGE },
      borders,
      margins: { top: 40, bottom: 40, left: 40, right: 40 },
      verticalAlign: VerticalAlign.TOP,
      children: fs.existsSync(fp)
        ? [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { after: 35 },
              children: [new ImageRun({ data: fs.readFileSync(fp), type: 'png', transformation: { width: w, height: h } })],
            }),
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { line: 240 },
              children: [new TextRun({ text: cap, italics: true, bold: true, size: 19, color: COLOR_TEXT, font: FONT })],
            }),
          ]
        : [new Paragraph({ text: cap })],
    });

  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [new TableRow({ children: [makeCell(p1, cap1, w1, h1), makeCell(p2, cap2, w2, h2)] })],
    margins: { top: 60, bottom: 90 },
  });
}

function codeBlock(lines) {
  const borderSpec = { style: BorderStyle.SINGLE, size: 4, color: '000000' };
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            shading: { fill: 'F8F9FA', type: ShadingType.CLEAR, color: 'auto' },
            borders: { top: borderSpec, bottom: borderSpec, left: borderSpec, right: borderSpec },
            margins: { top: 80, bottom: 80, left: 110, right: 110 },
            children: lines.map(
              (line) =>
                new Paragraph({
                  spacing: { after: 20, line: 235 },
                  children: [new TextRun({ text: line, font: 'Consolas', size: 19, color: COLOR_TEXT })],
                })
            ),
          }),
        ],
      }),
    ],
  });
}

// Bloc Annexe complet et ultra-lisible pour chacune des 26 interfaces
function annexeInterface({ code, title, fileName, role, desc, tech, imgW = 565, imgH = 353 }) {
  return [
    h3(`${code} — ${title}`),
    ...fig(fileName, `${code} : ${title}`, imgW, imgH),
    pLead('Profil et rôle métier :', role, 310),
    pLead('Description visuelle et fonctionnelle :', desc, 310),
    pLead('Fonctionnement technique (API & Sécurité) :', tech, 310),
  ];
}

async function buildExactUASZReport() {
  const noBorder = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const borderBlack = { style: BorderStyle.SINGLE, size: 4, color: '000000' };

  const logoPara = [];
  if (fs.existsSync(UASZ_LOGO_PATH)) {
    logoPara.push(
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { before: 40, after: 60 },
        children: [
          new ImageRun({
            data: fs.readFileSync(UASZ_LOGO_PATH),
            type: 'jpg',
            transformation: { width: 124, height: 120 },
          }),
        ],
      })
    );
  }

  // Lignes vides exactes du tableau Membres du jury comme sur le modèle officiel UASZ
  const emptyJuryRow = () =>
    new TableRow({
      height: { value: 490, rule: HeightRule.ATLEAST },
      children: [0, 1, 2, 3].map(
        () =>
          new TableCell({
            width: { size: 25, type: WidthType.PERCENTAGE },
            borders: { top: borderBlack, bottom: borderBlack, left: borderBlack, right: borderBlack },
            children: [
              new Paragraph({
                children: [new TextRun({ text: '', size: 24, font: FONT })],
              }),
            ],
          })
      ),
    });

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: FONT, size: 24, color: COLOR_TEXT },
        },
      },
    },
    sections: [
      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 1 : PAGE DE GARDE IDENTIQUE À 100 % AU MODÈLE UASZ FOURNI
      // ═══════════════════════════════════════════════════════════════════════
      {
        properties: {
          page: {
            margin: { top: 1250, right: 1417, bottom: 1150, left: 1417 },
          },
        },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 40 },
            children: [
              new TextRun({
                text: 'UNIVERSITE ASSANE SECK DE ZIGUINCHOR',
                bold: true,
                size: 38,
                color: '00B050',
                font: FONT,
              }),
            ],
          }),

          ...logoPara,

          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 30 },
            children: [new TextRun({ text: 'UFR DES SCIENCES ET TECHNOLOGIES', bold: true, size: 32, color: COLOR_TEXT, font: FONT })],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 30 },
            children: [new TextRun({ text: 'Département Informatique', bold: true, size: 32, color: COLOR_TEXT, font: FONT })],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 30 },
            children: [new TextRun({ text: 'Licence en Ingénierie Informatique', bold: true, size: 32, color: COLOR_TEXT, font: FONT })],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 60 },
            children: [new TextRun({ text: '-----------------------------------------------------', bold: true, size: 32, color: COLOR_TEXT, font: FONT })],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 80 },
            children: [new TextRun({ text: 'Projet opérationnel', bold: true, size: 32, color: COLOR_TEXT, font: FONT })],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { after: 160, line: 280 },
            children: [
              new TextRun({ text: 'Projet :  ', bold: true, size: 30, color: COLOR_TEXT, font: FONT }),
              new TextRun({
                text: 'Conception et implémentation d’une plateforme web intelligente multi-dépôts de gestion des stocks de quincaillerie (StockPro Ziguinchor)',
                bold: true,
                size: 30,
                color: COLOR_TEXT,
                font: FONT,
              }),
            ],
          }),

          // Tableau 2 colonnes sans bordures (exactement comme le modèle UASZ)
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            borders: {
              top: noBorder,
              bottom: noBorder,
              left: noBorder,
              right: noBorder,
              insideHorizontal: noBorder,
              insideVertical: noBorder,
            },
            rows: [
              new TableRow({
                children: [
                  new TableCell({
                    width: { size: 62, type: WidthType.PERCENTAGE },
                    borders: { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder },
                    children: [
                      new Paragraph({
                        spacing: { line: 340, after: 20 },
                        children: [new TextRun({ text: 'Présentés et soutenu par', bold: true, size: 24, color: COLOR_TEXT, font: FONT })],
                      }),
                      new Paragraph({
                        bullet: { level: 0 },
                        spacing: { line: 340, after: 20 },
                        children: [new TextRun({ text: '202300449  Mame Diarra NDIAYE', bold: true, size: 24, color: COLOR_TEXT, font: FONT })],
                      }),
                      new Paragraph({
                        bullet: { level: 0 },
                        spacing: { line: 340 },
                        children: [new TextRun({ text: '202101544  Mame Faty DIOP', bold: true, size: 24, color: COLOR_TEXT, font: FONT })],
                      }),
                    ],
                  }),
                  new TableCell({
                    width: { size: 38, type: WidthType.PERCENTAGE },
                    borders: { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder },
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { line: 340, after: 20 },
                        children: [new TextRun({ text: 'Encadrant/Maître de stage', bold: true, size: 24, color: COLOR_TEXT, font: FONT })],
                      }),
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { line: 340 },
                        children: [new TextRun({ text: 'M. NIANG', bold: true, size: 24, color: COLOR_TEXT, font: FONT })],
                      }),
                    ],
                  }),
                ],
              }),
            ],
          }),

          new Paragraph({
            spacing: { before: 150, after: 60 },
            children: [new TextRun({ text: 'Membres du jury :', bold: true, size: 24, color: COLOR_TEXT, font: FONT })],
          }),

          // Tableau Membres du jury à 4 colonnes noires et 5 lignes vierges identique au modèle
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              new TableRow({
                height: { value: 510, rule: HeightRule.ATLEAST },
                children: ['Prénom et nom', 'Grade', 'Qualité', 'Structure'].map(
                  (col) =>
                    new TableCell({
                      width: { size: 25, type: WidthType.PERCENTAGE },
                      borders: { top: borderBlack, bottom: borderBlack, left: borderBlack, right: borderBlack },
                      verticalAlign: VerticalAlign.CENTER,
                      children: [
                        new Paragraph({
                          alignment: AlignmentType.CENTER,
                          children: [new TextRun({ text: col, bold: true, size: 24, color: COLOR_TEXT, font: FONT })],
                        }),
                      ],
                    })
                ),
              }),
              emptyJuryRow(),
              emptyJuryRow(),
              emptyJuryRow(),
              emptyJuryRow(),
              emptyJuryRow(),
            ],
          }),

          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 160 },
            children: [new TextRun({ text: 'Année universitaire : 2025-2026', bold: true, size: 28, color: COLOR_TEXT, font: FONT })],
          }),
        ],
      },

      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 2 : CORPS DU RAPPORT (RESPECT STRICT DU MODÈLE & DU NOMBRE DE PAGES)
      // Marges : 2,5 cm (1417 twips) | Police : Times New Roman 12 pt | Interligne 1,5
      // ═══════════════════════════════════════════════════════════════════════
      {
        properties: {
          page: {
            margin: { top: 1417, right: 1417, bottom: 1417, left: 1417 },
            pageNumbers: { start: 1 },
          },
        },
        headers: {
          default: new Header({
            children: [
              new Paragraph({
                alignment: AlignmentType.RIGHT,
                border: { bottom: { color: '94A3B8', space: 3, style: BorderStyle.SINGLE, size: 4 } },
                children: [
                  new TextRun({
                    text: 'UASZ — Licence en Ingénierie Informatique | Projet opérationnel StockPro Ziguinchor (2025-2026)',
                    italics: true,
                    size: 19,
                    color: '334155',
                    font: FONT,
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
                border: { top: { color: '94A3B8', space: 3, style: BorderStyle.SINGLE, size: 4 } },
                children: [
                  new TextRun({
                    text: 'Mame Diarra NDIAYE (202300449) & Mame Faty DIOP (202101544) — Encadrant : M. NIANG   |   Page ',
                    size: 19,
                    color: COLOR_TEXT,
                    font: FONT,
                  }),
                  new TextRun({ children: [PageNumber.CURRENT], bold: true, size: 20, color: COLOR_TEXT, font: FONT }),
                  new TextRun({ text: ' sur ', size: 19, color: COLOR_TEXT, font: FONT }),
                  new TextRun({ children: [PageNumber.TOTAL_PAGES], bold: true, size: 20, color: COLOR_TEXT, font: FONT }),
                ],
              }),
            ],
          }),
        },
        children: [
          // ───────────────────────────────────────────────────────────────────
          // REMERCIEMENTS (1 PAGE MAX — STRICTEMENT 1 PAGE)
          // ───────────────────────────────────────────────────────────────────
          h1('Remerciements'),
          p('Au terme de ce projet opérationnel réalisé en vue de l’obtention de la Licence en Ingénierie Informatique à l’Université Assane Seck de Ziguinchor (UASZ), nous tenons à exprimer notre profonde gratitude à toutes les personnes qui ont contribué à la réussite de ce travail.'),
          bullet('Nous adressons nos remerciements les plus sincères à notre encadrant, Monsieur NIANG, pour sa disponibilité constante, la rigueur de son suivi méthodologique, ses orientations scientifiques et ses exigences de qualité en Génie Logiciel tout au long de ce projet.', 'À notre encadrant Monsieur NIANG :'),
          bullet('Nous exprimons notre vive reconnaissance au Directeur de l’UFR des Sciences et Technologies, au Chef du Département Informatique ainsi qu’à l’ensemble des enseignants-chercheurs de l’UASZ pour la solidité de la formation reçue durant notre cursus.', 'Au corps professoral de l’UASZ :'),
          bullet('Nous remercions respectueusement les honorables membres du jury pour l’honneur qu’ils nous font en acceptant d’examiner et d’évaluer ce travail.', 'Aux membres du jury :'),
          bullet('Nos remerciements vont également aux gérants, magasiniers et vendeurs des quincailleries de Ziguinchor (quartiers Escale, Boucotte, Tilène et Boutout) pour leur accueil et le partage concret de leurs besoins métiers.', 'Aux professionnels de Ziguinchor :'),
          bullet('Enfin, nous remercions chaleureusement nos parents, nos familles et nos camarades de promotion pour leur soutien moral, leurs prières et leurs encouragements constants.', 'À nos familles et proches :'),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // RÉSUMÉ TECHNIQUE (1 PAGE MAX — STRICTEMENT 1 PAGE)
          // ───────────────────────────────────────────────────────────────────
          h1('Résumé technique'),
          pLead('Contexte :', 'À Ziguinchor et en Casamance, l’essor rapide des chantiers de Bâtiment et Travaux Publics (BTP) intensifie l’activité des quincailleries réparties entre un magasin principal de vente au comptoir et plusieurs dépôts périphériques de stockage. La gestion traditionnelle sur cahiers ou feuilles isolées provoque des ruptures imprévues sur les matériaux critiques (ciment, fers à béton, PVC), des pertes par péremption (peintures, colles), des écarts de caisse et une absence de séparation des accès informatiques.'),
          pLead('Mission principale :', 'Concevoir, développer, tester et déployer la plateforme web Full-Stack « StockPro Ziguinchor ». L’application offre six interfaces métiers strictement différenciées (Administrateur, Gestionnaire de Stock, Vendeur Comptoir, Gestionnaire des Commandes, Fournisseur Partenaire et Client BTP), permet l’ajout collaboratif de nouveaux produits (y compris par le Vendeur Comptoir), garantit la déduction atomique des stocks en caisse, intègre un Centre des Alertes proactif (seuils et péremptions), génère des étiquettes QR Code / PDF / Excel et prend en charge les paiements mobiles Wave et Orange Money.'),
          pLead('Stack technique :', 'Frontend SPA en React 18, TypeScript 5, Vite 5, TanStack React Query v5, Recharts et Lucide React. Backend RESTful en Node.js, Express.js, TypeScript, Prisma ORM (transactions ACID sur SQLite 3 / PostgreSQL), sécurité JWT + Bcrypt + Helmet + validation Zod, documentation Swagger OpenAPI 3.0, tests automatisés Vitest & Supertest (26/26 tests réussis) et déploiement Cloud unifié (Vercel Serverless Node 22 & Docker).'),
          pLead('Méthode de gestion de projet :', 'Démarche Agile hybride Scrum / Kanban structurée en quatre sprints de deux semaines (8 semaines), ponctuée de revues régulières avec l’encadrant, gestion de versions Git sur dépôt distant et répartition complémentaire des modules au sein du binôme.'),
          pLead('Mots-clés :', 'Génie Logiciel, Gestion de Stock Multi-Dépôts, Quincaillerie, RBAC 6 Rôles, Transactions ACID, Alertes Proactives, React 18, TypeScript, Express, Prisma ORM, Vitest, Ziguinchor.'),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // GLOSSAIRE ET SIGLES (1 PAGE)
          // ───────────────────────────────────────────────────────────────────
          h1('Glossaire et sigles'),
          academicTable(
            ['Sigle / Terme', 'Signification et rôle dans le projet'],
            [
              ['ACID', 'Atomicité, Cohérence, Isolation, Durabilité — Garantie transactionnelle empêchant tout stock négatif ou corrompu.'],
              ['API REST', 'Application Programming Interface RESTful — Architecture d’échange HTTP/JSON normalisée entre React et Express.'],
              ['BTP', 'Bâtiment et Travaux Publics — Secteur d’activité principal des clients et partenaires de la quincaillerie.'],
              ['CI/CD', 'Intégration Continue / Déploiement Continu — Chaîne automatisée de build, tests Vitest et mise en production Cloud.'],
              ['EAN-13', 'Standard international de code-barres commercial identifiant chaque article de quincaillerie (préfixe 604 au Sénégal).'],
              ['FCFA (XOF)', 'Franc de la Communauté Financière Africaine — Devise de valorisation des stocks, commandes et ventes.'],
              ['GL', 'Génie Logiciel — Ensemble des méthodes, patrons et normes d’ingénierie appliqués à la conception du logiciel.'],
              ['JWT', 'JSON Web Token (RFC 7519) — Jeton signé d’authentification sans état portant l’identifiant et le rôle de l’utilisateur.'],
              ['KPI', 'Key Performance Indicator — Indicateur clé de performance affiché en temps réel sur les tableaux de bord.'],
              ['MLD', 'Modèle Logique de Données — Schéma relationnel normalisé définissant les tables, clés primaires (PK) et étrangères (FK).'],
              ['OM', 'Orange Money — Solution de paiement mobile opérée au Sénégal, intégrée aux côtés de Wave et des espèces.'],
              ['OpenAPI / Swagger', 'Standard de documentation interactive exposant et testant les routes de l’API sur le portail /api-docs.'],
              ['ORM', 'Object-Relational Mapping — Couche d’accès typée reliant TypeScript au SGBD relationnel via Prisma ORM.'],
              ['RBAC', 'Role-Based Access Control — Contrôle d’accès basé sur les 6 rôles métiers côté interface et côté serveur.'],
              ['SPA', 'Single Page Application — Application web monopage réactive évitant tout rechargement complet du navigateur.'],
              ['UASZ', 'Université Assane Seck de Ziguinchor.'],
              ['UML', 'Unified Modeling Language — Langage normalisé de modélisation graphique orientée objet (14 diagrammes réalisés).'],
            ],
            [22, 78],
            20
          ),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // SOMMAIRE SYNTHÉTIQUE CONFORME AU MODÈLE
          // ───────────────────────────────────────────────────────────────────
          h1('Sommaire'),
          academicTable(
            ['Section / Chapitre', 'Intitulé réglementaire (Canevas UASZ)', 'Quota modèle'],
            [
              ['Liminaire', 'Remerciements, Résumé technique, Glossaire et sigles', '1 p. + 1 p. + 1 p.'],
              ['Introduction', 'Contexte, Problématique technique, Objectif GL, Annonce du plan', '1 – 2 pages'],
              ['Chapitre 1', 'Gestion de projet et approche méthodologique (Scrum/Kanban, Qualité, Choix, Rôles)', '1 – 3 pages'],
              ['Chapitre 2', 'Spécification et Analyse des besoins — Cahier des charges & 7 Diagrammes UML', '2 – 6 pages'],
              ['Chapitre 3', 'Conception du système (Architecture, Patterns, 6 Diagrammes GL & MLD)', '2 – 5 pages'],
              ['Chapitre 4', 'Implémentation et test fonctionnel (Outils, Solution, Algorithme, Exceptions, Tests)', '2 – 5 pages'],
              ['Conclusion', 'Bilan, Difficultés rencontrées, Perspectives et Bibliographie', '1 – 2 pages'],
              ['Annexe A', 'Catalogue visuel complet et explications détaillées des 26 captures d’interfaces', 'Hors quota (Complet)'],
            ],
            [18, 62, 20],
            21
          ),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // INTRODUCTION (1 - 2 PAGES -> CALIBRÉE SUR ~1,6 PAGE)
          // ───────────────────────────────────────────────────────────────────
          h1('Introduction'),
          h2('1. Contexte du projet'),
          p('Carrefour économique majeur du sud du Sénégal, la ville de Ziguinchor connaît une expansion soutenue des chantiers résidentiels, commerciaux et d’infrastructures publiques. Dans cet environnement, les quincailleries générales assurent l’approvisionnement quotidien des entrepreneurs de BTP, artisans maçons, plombiers, peintres, électriciens et particuliers en matériaux essentiels. Or, l’organisation physique d’une quincaillerie casamançaise repose généralement sur plusieurs sites distants : un magasin principal de vente au comptoir au centre-ville (quartier Escale) et un ou plusieurs entrepôts de stockage de gros en périphérie (zones de Boutout et du marché Tilène). Malgré l’importance des volumes financiers traités, le suivi des stocks et des ventes demeure majoritairement manuel sur des registres papier ou des feuilles de calcul isolées.'),

          h2('2. Problématique technique'),
          p('Cette absence de système d’information centralisé et transactionnel engendre des dysfonctionnements critiques : écarts permanents entre le stock théorique et le stock réel en dépôt, ruptures brutales sur les articles à forte rotation, pertes financières dues à la péremption non anticipée des produits chimiques (peintures, colles, adjuvants), lenteur de facturation au comptoir et absence totale d’isolation des accès entre l’administrateur, le magasinier, le vendeur, les fournisseurs et les clients.'),
          p('La problématique technique centrale de ce projet s’énonce donc ainsi : « Comment concevoir, sécuriser et déployer une plateforme web multi-dépôts offrant à chaque acteur métier sa propre interface dédiée, tout en garantissant l’atomicité temps réel des mouvements de stock, l’ajout collaboratif de produits, la détection proactive des alertes et l’intégration des paiements mobiles locaux ? »', true),

          h2('3. Objectif du rapport'),
          p('L’objectif de ce rapport est d’exposer avec rigueur comment nous avons appliqué les bonnes pratiques du Génie Logiciel tout au long du cycle de développement de la solution « StockPro Ziguinchor » : ingénierie des exigences ancrée sur le terrain, modélisation UML complète (14 diagrammes couvrant l’analyse et la conception), architecture logicielle 3-Tiers fortement typée en TypeScript, sécurité par rôles (RBAC), assurance qualité par tests automatisés (26 tests unitaires et d’intégration) et déploiement Cloud unifié.'),

          h2('4. Annonce du plan'),
          p('Afin de répondre méthodiquement à cette problématique, le présent document s’articule autour de quatre parties principales suivies d’une conclusion générale et d’une annexe visuelle exhaustive :'),
          bullet('présente le contexte d’ingénierie, la conduite de projet Agile Scrum/Kanban, les exigences qualité, la justification des choix techniques et la répartition des rôles au sein du binôme.', '(1) Environnement et approche méthodologique (Chapitre 1) :'),
          bullet('formalise le recueil des besoins, les exigences fonctionnelles et non fonctionnelles, les diagrammes UML d’analyse, les User Stories et les contraintes techniques.', '(2) Méthodes et spécification des besoins (Chapitre 2) :'),
          bullet('détaille l’architecture logicielle, les Design Patterns retenus ainsi que l’ensemble des diagrammes UML de conception Génie Logiciel et le modèle relationnel.', '(3) Réalisation conceptuelle du système (Chapitre 3) :'),
          bullet('expose les outils déployés, le développement des espaces métiers, les algorithmes critiques, la gestion des exceptions et la validation par tests automatisés et fonctionnels, complétés en Annexe A par les 26 captures expliquées de toutes les interfaces.', '(4) Implémentation et résultats de tests (Chapitre 4 & Annexe A) :'),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 1 : GESTION DE PROJET ET APPROCHE MÉTHODOLOGIQUE (1-3 PAGES -> ~2,7 PAGES)
          // ───────────────────────────────────────────────────────────────────
          h1('1. Gestion de projet et approche méthodologique'),
          h2('1.1 Contexte technique du projet en Génie Logiciel'),
          p('Le développement d’un progiciel de gestion de stock multi-dépôts et d’encaissement relève des systèmes d’information critiques : deux ventes simultanées sur un stock restreint ne doivent jamais produire un solde négatif, et un client ou un vendeur ne doit jamais pouvoir exécuter des opérations d’administration réservées à la direction. Ce contexte impose l’application stricte des principes du Génie Logiciel : atomicité transactionnelle (ACID), typage statique de bout en bout, séparation des couches et tests de non-régression automatisés.'),

          h2('1.2 Méthodologie : Agile (Scrum/Kanban), rituels et gestion de backlog'),
          p('Nous avons piloté le projet selon une approche Agile combinant Scrum (cadence itérative en 4 Sprints de deux semaines) et un tableau Kanban (colonnes À faire, En cours, En validation, Terminé). Chaque itération a respecté trois rituels : Sprint Planning (sélection et estimation des User Stories prioritaires du Product Backlog), point de synchronisation quotidien au sein du binôme, et Sprint Review avec démonstration fonctionnelle auprès de notre encadrant M. NIANG.'),

          ...fig('uasz_diag_01_scrum_kanban.png', 'Figure 1 : Planification Agile Scrum et progression incrémentale des 4 Sprints (8 semaines).', 565, 198),

          academicTable(
            ['Sprint', 'Période', 'Contenu du Sprint Backlog et livrables validés'],
            [
              ['Sprint 1', 'Sem. 1 – 2', 'Enquête terrain à Ziguinchor, cahier des charges, modélisation UML complète et schéma relationnel Prisma.'],
              ['Sprint 2', 'Sem. 3 – 4', 'API REST Express, authentification JWT/Bcrypt, contrôle RBAC 6 rôles, gestion multi-dépôts et catalogue.'],
              ['Sprint 3', 'Sem. 5 – 6', 'Caisse Vendeur ACID, ajout de nouveaux produits par le Vendeur, Centre des Alertes et paiement Wave/OM.'],
              ['Sprint 4', 'Sem. 7 – 8', 'Différenciation complète des 6 interfaces métiers, 26 tests Vitest/Supertest (100%) et déploiement Cloud.'],
            ],
            [15, 17, 68],
            20
          ),

          h2('1.3 Qualité exigée : couverture de tests, dette technique et normes de codage'),
          bullet('26 tests automatisés (Vitest & Supertest) vérifient 100 % des services critiques (authentification, création produit par l’Admin et le Vendeur, blocage HTTP 403 des profils non autorisés, mouvements ACID, alertes et Wave).', 'Couverture de tests :'),
          bullet('Zéro type implicite grâce à TypeScript strict côté client et serveur, factorisation des requêtes Axios avec rafraîchissement automatique du jeton JWT et grilles CSS responsives unifiées.', 'Maîtrise de la dette technique :'),
          bullet('Validation systématique par schémas Zod, conventions de nommage strictes, contrat OpenAPI 3.0 (Swagger) synchronisé et commits Git atomiques conventionnels.', 'Normes de codage :'),

          h2('1.4 Justification des choix technologiques'),
          academicTable(
            ['Couche', 'Choix retenu', 'Alternatives', 'Justification technique et opérationnelle'],
            [
              ['Frontend', 'React 18 + TypeScript + Vite 5', 'Angular, Vue', 'Modularité des 6 espaces métiers, cache réactif TanStack Query v5 et rapidité de build Vite.'],
              ['Backend', 'Node.js + Express + TypeScript', 'Spring, Django', 'Unification TypeScript Full-Stack, performance E/S JSON et compatibilité native Serverless Cloud.'],
              ['Persistance', 'Prisma ORM (SQLite / PostgreSQL)', 'SQL brut, TypeORM', 'Client fortement typé auto-généré, transactions ACID ($transaction) et portabilité SQL immédiate.'],
              ['Tests & Cloud', 'Vitest + Supertest / Docker & Vercel', 'Tests manuels seuls', 'Exécution complète en moins de 2 secondes et déploiement HTTPS permanent sans tunnel local.'],
            ],
            [16, 26, 18, 40],
            20
          ),

          h2('1.5 Répartition des rôles entre étudiants du groupe'),
          academicTable(
            ['Étudiante & Matricule', 'Modules pris en charge et responsabilités techniques'],
            [
              [
                '202300449 — Mame Diarra NDIAYE',
                'Architecture Backend Express/TypeScript, schéma Prisma ORM, authentification JWT/Bcrypt, sécurité RBAC 6 rôles (incluant les droits Vendeur sur les produits), transactions ACID des ventes/mouvements/transferts, service d’alertes, Swagger OpenAPI et tests d’intégration Supertest.',
              ],
              [
                '202101544 — Mame Faty DIOP',
                'Architecture Frontend React 18, réalisation des 6 interfaces dédiées par rôle (menus, thèmes et tableaux de bord distincts), refonte ergonomique du Centre des Alertes, formulaires d’ajout produit et caisse comptoir, intégration Wave/Orange Money/QR Code, design responsive et tests unitaires.',
              ],
            ],
            [30, 70],
            20
          ),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 2 : SPÉCIFICATION ET ANALYSE DES BESOINS (2-6 PAGES -> ~5,6 PAGES)
          // Ordre exact du modèle : Recueil -> BF -> BNF -> Diagrammes -> Acteurs/US -> Contraintes
          // ───────────────────────────────────────────────────────────────────
          h1('2. Spécification et Analyse des besoins (Cahier des charges)'),
          h2('2.1 Recueil des besoins (enquêtes, interviews, réunions)'),
          p('Le recueil des exigences s’est appuyé sur : (1) des observations directes en quincailleries à Ziguinchor (quartiers Escale, Tilène et Boutout) révélant la difficulté de synchroniser le comptoir de vente et l’entrepôt de gros ; (2) des interviews auprès des gérants, magasiniers et vendeurs exprimant notamment le besoin pour le vendeur d’enregistrer lui-même de nouveaux articles dès leur arrivée au rayon ; et (3) des réunions de cadrage pédagogique avec M. NIANG ayant orienté la séparation stricte des six interfaces métiers et l’ergonomie du Centre des Alertes.'),

          h2('2.2 Spécification des besoins fonctionnels'),
          bullet('Enrôlement public bloqué par défaut (actif = false) jusqu’à validation par l’Administrateur, authentification JWT et chargement automatique d’un espace de travail propre à chacun des 6 rôles.', 'BF1 — Authentification et cloisonnement multi-profils :'),
          bullet('Ajout et modification d’articles (désignation, code EAN 604, famille, fournisseur, prix, seuil minimal, péremption, photo, QR Code) ouverts à l’Administrateur, au Gestionnaire de Stock et au Vendeur Comptoir (suppression réservée à l’Administrateur).', 'BF2 — Gestion collaborative du catalogue :'),
          bullet('Suivi temps réel des quantités par site (Magasin Escale, Entrepôt Boutout, Marché Tilène), réceptions fournisseurs, ajustements d’inventaire et transferts inter-dépôts atomiques.', 'BF3 — Gestion multi-dépôts et traçabilité des mouvements :'),
          bullet('Vérification instantanée du stock disponible, encaissement comptoir (Espèces, Wave, Orange Money), décrémentation atomique et émission du reçu numéroté REC-XXXX.', 'BF4 — Caisse comptoir et facturation :'),
          bullet('Détection automatique des ruptures, stocks faibles et péremptions proches, configuration des seuils/canaux (In-App, Email, SMS +221), gestion des bons de commande PDF, portail B2B fournisseur, boutique client et suivi des avis/litiges.', 'BF5 — Alertes proactives, approvisionnements et litiges :'),

          h2('2.3 Spécification des besoins non fonctionnels'),
          p('Le système garantit : une réactivité élevée (temps de réponse API < 100 ms), l’intégrité transactionnelle ACID absolue des soldes de stock, une ergonomie responsive sans débordement du grand écran au smartphone (390 px), une traçabilité immuable des opérations et une portabilité Cloud native.'),

          h2('2.4 Diagrammes UML d’analyse : cas d’utilisation, séquences, activités, états-transitions'),
          p('Les sept diagrammes ci-dessous modélisent l’intégralité de la vue fonctionnelle et dynamique du système : le périmètre global des 6 acteurs (Figure 2), le focus sur les permissions élargies du Vendeur Comptoir (Figure 3), les trois séquences critiques d’inscription, d’ajout produit et de vente ACID (Figures 4, 5 et 6), le processus d’activités (Figure 7) et l’automate d’états-transitions des commandes (Figure 8).'),

          twoFigsRow(
            'uasz_diag_02_cas_utilisation_global.png',
            'Figure 2 : Cas d’utilisation global (6 acteurs & RBAC).',
            278,
            194,
            'uasz_diag_03_uc_vendeur_detail.png',
            'Figure 3 : Cas d’utilisation détaillé du Vendeur Comptoir.',
            278,
            194
          ),

          twoFigsRow(
            'uasz_diag_04_seq_inscription_admin.png',
            'Figure 4 : Séquence — Inscription & approbation Admin.',
            278,
            185,
            'uasz_diag_05_seq_ajout_produit_vendeur.png',
            'Figure 5 : Séquence — Ajout produit par le Vendeur.',
            278,
            185
          ),

          twoFigsRow(
            'uasz_diag_06_seq_vente_caisse.png',
            'Figure 6 : Séquence — Vente comptoir ACID & alerte.',
            278,
            195,
            'uasz_diag_07_activites_metier.png',
            'Figure 7 : Diagramme d’activités métier vente & stock.',
            225,
            195
          ),

          ...fig('uasz_diag_08_etats_transitions.png', 'Figure 8 : Diagramme d’états-transitions UML du cycle de vie d’un Bon de Commande.', 555, 208),

          h2('2.5 Acteurs, User Stories et critères d’acceptation'),
          academicTable(
            ['ID', 'Acteur métier', 'User Story principale', 'Critère d’acceptation vérifié'],
            [
              ['US-01', 'Administrateur', 'Approuver les nouveaux comptes et superviser tous les dépôts.', 'Compte créé avec actif=false ; HTTP 403 avant activation Admin.'],
              ['US-02', 'Vendeur Comptoir', 'Ajouter un nouveau produit au catalogue depuis mon espace caisse.', 'Bouton « + Nouveau Produit » actif ; POST /api/produits -> 201.'],
              ['US-03', 'Vendeur Comptoir', 'Encaisser une vente (Wave/OM/Espèces) avec reçu immédiat.', 'Déduction atomique ACID ; rejet HTTP 400 si stock insuffisant.'],
              ['US-04', 'Gestionnaire Stock', 'Gérer les entrées, inventaires et transferts inter-dépôts.', 'Débit source et crédit destination simultanés et tracés.'],
              ['US-05', 'Gest. Commandes', 'Piloter le cycle des bons de commande et régler les fournisseurs.', 'Workflow complet, édition PDF et incrémentation à réception.'],
              ['US-06', 'Fournisseur / Client', 'Accéder uniquement à mon portail dédié (B2B ou Boutique BTP).', 'Menus réduits (4 rubriques) et routes internes bloquées (403).'],
            ],
            [9, 19, 38, 34],
            19
          ),

          h2('2.6 Contraintes : performance, sécurité, évolutivité, maintenabilité'),
          bullet('Mise en cache intelligente TanStack Query, indexation des clés étrangères et codes EAN, temps de traitement API < 50 ms en moyenne.', 'Performance :'),
          bullet('Hachage Bcrypt (coût 10), jetons JWT signés avec expiration, en-têtes Helmet, validation Zod systématique et double contrôle RBAC (React + Express).', 'Sécurité :'),
          bullet('Architecture sans état (Stateless API) supportant l’ajout illimité de dépôts et la migration directe SQLite vers PostgreSQL via Prisma.', 'Évolutivité :'),
          bullet('Typage strict TypeScript, découpage modulaire clair, contrat OpenAPI 3.0 et suite de non-régression Vitest.', 'Maintenabilité :'),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 3 : CONCEPTION DU SYSTÈME (2-5 PAGES -> ~4,7 PAGES)
          // Architecture, Patterns, Composants, Packages, Déploiement, Classes, Objets
          // ───────────────────────────────────────────────────────────────────
          h1('3. Conception du système'),
          h2('3.1 Architecture logicielle et patrons de conception (Design Patterns)'),
          p('La plateforme repose sur une architecture 3-Tiers découplée (Présentation SPA React 18, Couche Métier API REST Express, Persistance relationnelle Prisma ORM) structurée autour de quatre Design Patterns majeurs : (1) Layered Architecture séparant routes, services et accès données ; (2) Chain of Responsibility dans le pipeline de middlewares (Helmet -> CORS -> authenticateJWT -> requireRole -> Zod -> Contrôleur) ; (3) Singleton sur l’instance PrismaClient ; et (4) Strategy Pattern pour les modes de paiement (Wave, Orange Money, Espèces) et canaux d’alertes.'),

          ...fig('uasz_diag_09_architecture_3tiers.png', 'Figure 9 : Architecture logicielle 3-Tiers et chaîne de sécurité RBAC.', 560, 215),

          h2('3.2 Diagramme de composants et Diagramme de packages UML'),
          p('Le diagramme de composants (Figure 10) illustre l’assemblage modulaire entre les briques React (AuthProvider, 6 Dashboards spécialisés, Centre des Alertes, client Axios) et les services Express (contrôleurs REST, AlerteService Cron, WaveService/PDFKit, Swagger et Prisma). Le diagramme de packages (Figure 11) formalise l’organisation physique propre des répertoires frontend/src et backend/src.'),

          twoFigsRow(
            'uasz_diag_10_composants.png',
            'Figure 10 : Diagramme de composants UML Full-Stack.',
            278,
            195,
            'uasz_diag_11_packages.png',
            'Figure 11 : Diagramme de packages UML (Frontend & Backend).',
            278,
            195
          ),

          h2('3.3 Diagramme de déploiement et topologie Cloud unifiée'),
          p('Afin d’offrir un véritable déploiement accessible partout en HTTPS TLS 1.3 sans dépendre d’un poste local, le bundle statique React et le serveur Express + Prisma Linux (Node.js 22 / conteneur Docker) sont réunis dans un nœud Cloud unifié interrogé par les postes de direction, le terminal caisse vendeur et les smartphones 4G/Wi-Fi, en liaison avec les passerelles Wave, Orange Money et Email/SMS (+221).'),

          ...fig('uasz_diag_14_deploiement.png', 'Figure 12 : Diagramme de déploiement physique et topologie Cloud unifiée.', 555, 245),

          h2('3.4 Diagramme de classes UML et Modèle Logique de Données (MLD)'),
          p('Le modèle conceptuel de classes (Figure 13) s’articule autour de 11 entités normalisées en 3e Forme Normale (3FN). La classe-association StockDepot porte la quantité exacte d’un Produit dans chaque Depot (contrainte d’unicité composite produitId + depotId), tandis que LigneCommande détaille les articles de chaque BonCommande.'),

          ...fig('uasz_diag_12_classes.png', 'Figure 13 : Diagramme de classes UML conceptuel complet (11 entités métiers).', 555, 355),

          academicTable(
            ['Table MLD', 'Clé Primaire', 'Clés Étrangères (FK)', 'Attributs principaux'],
            [
              ['User', 'id (CUID)', 'depotId, fournisseurId', 'prenom, nom, email (UNIQUE), passwordHash, role (6 profils), actif'],
              ['Produit', 'id (CUID)', 'familleId, sousFamilleId, fournisseurId', 'nom, codeBarres (UNIQUE), photo, prixAchat, prixVente, stockMin, datePeremption'],
              ['Depot / StockDepot', 'id (CUID)', 'produitId -> Produit, depotId -> Depot', 'nom, adresse / quantite (Int >= 0, UNIQUE produitId+depotId)'],
              ['Mouvement', 'id (CUID)', 'produitId, depotId, userId', 'type (ENTREE, SORTIE, AJUSTEMENT, TRANSFERT), quantite, motif, createdAt'],
              ['BonCommande / Ligne', 'id (CUID)', 'fournisseurId / commandeId, produitId', 'numero (UNIQUE), statut, montantTotal / quantite, prixUnitaire'],
              ['Alerte / Avis / Litige', 'id (CUID)', 'produitId, userId', 'type, seuil, active / note (1-5), commentaire / reference, statut, priorite'],
            ],
            [20, 14, 26, 40],
            19
          ),

          h2('3.5 Diagramme d’objets UML'),
          p('Le diagramme d’objets (Figure 14) matérialise un état mémoire réel après une vente au Magasin Principal Escale par le vendeur Ousmane Fall : la sortie de 8 sacs de Ciment SOCOCIM 50 kg abaisse l’instance StockDepot à 12 unités (sous le seuil minimal de 20), activant aussitôt une instance Alerte de rupture imminente.'),

          ...fig('uasz_diag_13_objets.png', 'Figure 14 : Diagramme d’objets UML — Instance concrète de vente comptoir et d’alerte active.', 555, 215),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 4 : IMPLÉMENTATION ET TEST FONCTIONNEL (2-5 PAGES -> ~4,8 PAGES)
          // Outils -> Développement solution -> Algorithme -> Exceptions -> Tests
          // ───────────────────────────────────────────────────────────────────
          h1('4. Implémentation et test fonctionnel'),
          h2('4.1 Outils et technologies utilisés'),
          academicTable(
            ['Domaine', 'Technologies et versions déployées', 'Usage dans le projet'],
            [
              ['Frontend SPA', 'React 18.2, TypeScript 5.3, Vite 5.4, TanStack Query v5, Recharts, Lucide', 'Développement des 6 interfaces dédiées par rôle, graphiques et cache réactif.'],
              ['Backend & ORM', 'Node.js 22, Express 4.18, Prisma ORM 5.22, SQLite 3 / PostgreSQL, Zod', 'API RESTful, transactions ACID multi-dépôts et validation stricte des schémas.'],
              ['Sécurité & Docs', 'JSON Web Token (JWT), Bcryptjs, Helmet, PDFKit, ExcelJS, QRCode, Swagger', 'Authentification, hachage, bons PDF, inventaires Excel et portail /api-docs.'],
              ['Qualité & Cloud', 'Vitest 1.6, Supertest, Git/GitHub, Docker, Vercel Serverless Node 22', 'Suite de 26 tests automatisés et déploiement Cloud Full-Stack unifié.'],
            ],
            [18, 40, 42],
            20
          ),

          h2('4.2 Développement de la solution : 6 espaces métiers distincts et Centre des Alertes'),
          p('Conformément aux exigences fonctionnelles, chaque acteur connecté accède à une interface dédiée dotée de sa propre barre de navigation, de son thème visuel et de ses actions exclusives : Espace Administrateur (15 menus, supervision complète), Espace Vendeur Comptoir (6 menus, caisse rapide Wave/OM/Espèces et ajout direct de nouveaux produits au catalogue), Espace Gestionnaire de Stock (10 menus logistiques et pilotage des 3 dépôts), Centrale Gestionnaire des Commandes, Portail Fournisseur B2B et Boutique Client BTP. L’ensemble exhaustif des 26 captures d’écran commentées est présenté en Annexe A.'),

          twoFigsRow(
            'uasz_hd_02_admin_dashboard.png',
            'Figure 15 : Espace Administrateur (Direction & Supervision).',
            278,
            174,
            'uasz_hd_04_centre_alertes.png',
            'Figure 16 : Centre des Alertes proactif refondu (/alertes).',
            278,
            174
          ),

          twoFigsRow(
            'uasz_hd_05_vendeur_dashboard.png',
            'Figure 17 : Espace Vendeur (Caisse & bouton + Nouveau Produit).',
            278,
            174,
            'uasz_hd_09_gestionnaire_dashboard.png',
            'Figure 18 : Espace Gestionnaire de Stock (Pilotage des 3 dépôts).',
            278,
            174
          ),

          h2('4.3 Description de l’algorithme transactionnel de vente et d’alerte'),
          p('L’algorithme critique ci-dessous garantit l’atomicité ACID lors d’un encaissement comptoir par le Vendeur : lecture verrouillée du stock du dépôt, rejet immédiat si la quantité est insuffisante, déduction du stock, création du mouvement de sortie numéroté et déclenchement automatique d’une alerte si le seuil minimal est atteint.'),

          codeBlock([
            'FONCTION EnregistrerVenteComptoir(user, depotId, produitId, qte, modePaiement) :',
            '  VERIFIER user.role DANS ["ADMIN", "VENDEUR"] // Garde RBAC',
            '  EXECUTER prisma.$transaction(TX) :           // Bloc atomique ACID',
            '    stock <- TX.stockDepot.findUnique({ produitId, depotId })',
            '    SI stock == NULL OU stock.quantite < qte ALORS LEVER HTTP_400("Stock insuffisant")',
            '    nouveauSolde <- stock.quantite - qte',
            '    TX.stockDepot.update({ where: { id: stock.id }, data: { quantite: nouveauSolde } })',
            '    TX.mouvement.create({ type: "SORTIE", quantite: qte, motif: "Vente " + modePaiement, userId: user.id })',
            '    SI nouveauSolde <= produit.stockMin ALORS AlerteService.creerAlerteSeuil(TX, produit, nouveauSolde)',
            '  RETOURNER HTTP_201({ recu: GenererNumeroRecu(), stockRestant: nouveauSolde })',
          ]),

          h2('4.4 Gestion des exceptions'),
          p('Une stratégie défensive multiniveau protège l’application : (1) validation préventive des entrées par Zod renvoyant HTTP 400 avec le détail des champs invalides ; (2) interception des accès non authentifiés (HTTP 401) ou non autorisés selon le rôle (HTTP 403, ex. tentative d’ajout ou de suppression produit par un client) ; (3) détection des conflits d’unicité EAN/email (HTTP 409) ; et (4) capture globale par le middleware Express errorHandler et le composant React ErrorBoundary.'),

          h2('4.5 Tests unitaires et d’intégration'),
          p('L’assurance qualité a été validée par 26 tests automatisés exécutés sous Vitest et Supertest (taux de succès de 100 % en 1,8 seconde), complétés par des tests fonctionnels sur chacun des 6 profils métiers :'),

          academicTable(
            ['Suite de tests Vitest / Supertest', 'Vérifications effectuées', 'Score', 'Statut'],
            [
              ['tests/unit/alerteService.test.ts', 'Détection des seuils minimums, péremptions proches et canaux Email/SMS.', '3 / 3', '100 % Validé'],
              ['tests/unit/waveService.test.ts', 'Création session Wave Checkout, validation téléphone +221 et webhooks.', '6 / 6', '100 % Validé'],
              ['tests/integration/auth.test.ts', 'Login JWT valide (200), mot de passe erroné (401), compte inactif (403), /auth/me.', '6 / 6', '100 % Validé'],
              ['tests/integration/produits.test.ts', 'Catalogue, ajout autorisé ADMIN (201) et VENDEUR (201), rejet client USER (403).', '6 / 6', '100 % Validé'],
              ['tests/integration/mouvements.test.ts', 'Entrée stock (201), sortie valide (201), blocage stock insuffisant ACID (400).', '5 / 5', '100 % Validé'],
              ['TOTAL GÉNÉRAL AUTOMATISÉ', '5 suites complètes sans aucune régression', '26 / 26', 'SUCCÈS (100 %)'],
            ],
            [30, 44, 11, 15],
            19
          ),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CONCLUSION (1 - 2 PAGES -> ~1,5 PAGE)
          // Bilan -> Difficultés rencontrées -> Perspectives + Bibliographie
          // ───────────────────────────────────────────────────────────────────
          h1('Conclusion'),
          h2('1. Bilan'),
          p('Ce projet opérationnel de Licence en Ingénierie Informatique nous a permis de concevoir, développer, tester et préparer pour la production Cloud la plateforme complète « StockPro Ziguinchor ». L’ensemble des objectifs du cahier des charges a été atteint : mise en place de six interfaces métiers strictement cloisonnées et ergonomiques, ouverture sécurisée de l’ajout de produits au Vendeur Comptoir, gestion transactionnelle ACID multi-dépôts éliminant les ruptures silencieuses, Centre des Alertes proactif, facturation et paiements mobiles Wave / Orange Money, exports PDF/Excel et validation intégrale par 26 tests automatisés.'),
          p('Sur le plan pédagogique, ce travail réalisé en binôme sous l’encadrement de M. NIANG nous a permis de mettre en pratique avec rigueur toute la chaîne du Génie Logiciel, de l’analyse UML jusqu’au déploiement Cloud Full-Stack.'),

          h2('2. Difficultés rencontrées'),
          bullet('Garantir la cohérence simultanée des stocks entre plusieurs dépôts lors des ventes et transferts, résolue par l’emploi systématique des transactions atomiques Prisma ($transaction) et de contraintes composites.', 'Gestion de la concurrence transactionnelle :'),
          bullet('Différencier intégralement l’expérience visuelle et les menus des 6 profils tout en conservant un rendu responsive irréprochable sur ordinateurs portables et smartphones, résolue par une architecture de navigation dynamique par rôle et des grilles CSS adaptatives.', 'Personnalisation multi-rôles et responsive design :'),
          bullet('Unifier le Frontend React et l’API Express + Prisma Linux au sein d’une architecture Cloud autonome, résolue par un serveur unifié et un pipeline Serverless Node 22.', 'Déploiement Cloud Full-Stack :'),

          h2('3. Perspectives'),
          bullet('Raccordement aux API marchandes officielles de production Wave Business et Sonatel Orange Money WebPay pour une exploitation commerciale directe en quincaillerie à Ziguinchor.', 'Intégration financière marchande :'),
          bullet('Mise en place d’un mode Progressive Web App (PWA Offline-First) permettant d’encaisser au comptoir même en cas de coupure temporaire de connexion internet, avec resynchronisation automatique.', 'Mode hors-ligne résilient :'),
          bullet('Ajout d’un module d’analyse prédictive anticipant les commandes saisonnières de matériaux (saison sèche vs hivernage en Casamance).', 'Prévision intelligente des réapprovisionnements :'),

          h2('Bibliographie et Webographie'),
          bullet('Pressman, R. S. (2020). Software Engineering: A Practitioner’s Approach (9th ed.). McGraw-Hill.'),
          bullet('Audibert, L. (2019). UML 2 : De l’apprentissage à la pratique. Éditions Ellipses.'),
          bullet('Canevas officiel des Projets Opérationnels L3 — Département Informatique, UFR ST, Université Assane Seck de Ziguinchor (2025-2026).'),
          bullet('Documentations officielles : React 18 (https://react.dev), Prisma ORM (https://www.prisma.io/docs), Vitest (https://vitest.dev) et OpenAPI 3.0 (https://swagger.io).'),

          pageBreak(),

          // ═══════════════════════════════════════════════════════════════════
          // ANNEXE A : CATALOGUE COMPLET DE TOUTES LES CAPTURES D'INTERFACES
          // ET DE TOUS LES DIAGRAMMES GRAND FORMAT (HORS QUOTA DE CHAPITRES)
          // ═══════════════════════════════════════════════════════════════════
          h1('Annexe A : Captures complètes et explications détaillées de toutes les interfaces (26 écrans)'),
          p('Conformément aux normes académiques, cette annexe présente en grand format haute définition l’intégralité des 26 interfaces, espaces par rôle, modales et outils techniques de l’application « StockPro Ziguinchor », accompagnés chacun d’une explication claire et détaillée.'),

          ...annexeInterface({
            code: 'Capture A.01',
            title: 'Portail d’Authentification JWT, Inscription et Sélection des 6 Profils (/login)',
            fileName: 'uasz_hd_01_login.png',
            role: 'Tous les acteurs avant ouverture de session (Administrateur, Gestionnaire, Vendeur, Gest. Commandes, Fournisseur, Client BTP).',
            desc: 'Propose deux onglets : « Se connecter » (email/mot de passe) et « Demande d’accès / Inscription », ainsi que les accès rapides aux 6 profils métiers pour démonstration.',
            tech: 'Appelle POST /api/auth/login (Bcrypt + émission JWT) et POST /api/auth/register (création sécurisée avec actif = false en attente de validation par l’Administrateur).',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.02',
            title: 'Espace Administrateur — Tableau de Bord Exécutif (Direction & Supervision)',
            fileName: 'uasz_hd_02_admin_dashboard.png',
            role: 'Administrateur (admin@stockpro.sn — Charte Rose Poudré & 15 rubriques complètes).',
            desc: 'Réunit la bannière d’accueil avec bouton « + Nouveau Produit », les 4 KPIs globaux (248 produits, disponibles, ruptures, CA mensuel en FCFA), les courbes d’évolution du chiffre d’affaires, la répartition par catégorie, le flux d’alertes en direct et le Top 5 des ventes.',
            tech: 'Agrège en parallèle GET /api/produits, GET /api/alertes et GET /api/mouvements via TanStack Query et Recharts.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.03',
            title: 'Catalogue Général des Produits — Vue Administrateur (/produits)',
            fileName: 'uasz_hd_03_admin_produits.png',
            role: 'Administrateur disposant du contrôle intégral sur le référentiel d’articles.',
            desc: 'Affiche la recherche instantanée, les filtres par famille/stock bas/périmés et les cartes produits illustrées avec photo réelle, stock disponible, seuil minimal, prix en FCFA et les trois boutons d’action : QR Code, Modifier et Supprimer.',
            tech: 'Interroge GET /api/produits ; l’action DELETE /api/produits/:id est strictement réservée au rôle ADMIN.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.04',
            title: 'Centre des Alertes Intelligent Refondu (/alertes)',
            fileName: 'uasz_hd_04_centre_alertes.png',
            role: 'Administrateur, Gestionnaire de Stock et Gestionnaire des Commandes.',
            desc: 'Organisé sans aucun espace vide : 4 KPIs en tête (Alertes actives, Stock faible, Ruptures, Péremptions proches), liste illustrée des alertes à gauche avec jauges colorées et boutons « Voir produit / Réappro / Acquitter », et formulaire de paramétrage Email/SMS (+221) à droite.',
            tech: 'Propulsé par AlerteService, planification node-cron et journalisation dans HistoriqueAlerte.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.05',
            title: 'Espace Vendeur Comptoir — Tableau de Bord Caisse & Ajout Produit',
            fileName: 'uasz_hd_05_vendeur_dashboard.png',
            role: 'Vendeur Comptoir (vendeur@stockpro.sn — Charte Verte Émeraude & menu dédié de 6 rubriques).',
            desc: 'Isole strictement le vendeur dans son univers commercial (sans accès aux menus Admin). Met en avant les boutons « + Ajouter un Produit / + Nouveau Produit » et « Nouvelle Vente / Caisse », les indicateurs Wave/OM/Espèces et le catalogue de vérification immédiate.',
            tech: 'Piloté par VendeurDashboard et useAuth (canAddProduct activé pour ADMIN, GESTIONNAIRE et VENDEUR).',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.06',
            title: 'Catalogue Produits — Vue Spécifique Vendeur Comptoir (/produits)',
            fileName: 'uasz_hd_06_vendeur_produits.png',
            role: 'Vendeur Comptoir consultant les rayons et enrichissant le catalogue.',
            desc: 'Affiche les cartes produits avec les boutons « + Nouveau Produit », « QR », « Modifier » et le bouton vert « Vendre » ouvrant directement l’encaissement (le bouton Supprimer demeure masqué pour le vendeur).',
            tech: 'Autorisé sur POST et PUT /api/produits par requireRole("ADMIN", "GESTIONNAIRE", "VENDEUR").',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.07',
            title: 'Modale d’Ajout d’un Nouveau Produit ouverte par le Vendeur Comptoir',
            fileName: 'uasz_hd_07_vendeur_modal_ajout.png',
            role: 'Vendeur Comptoir, Gestionnaire de Stock et Administrateur.',
            desc: 'Formulaire complet permettant de saisir la désignation, générer un code-barres EAN 604 en un clic, choisir la famille et le fournisseur, fixer les prix d’achat/vente en FCFA, définir le seuil d’alerte, la date de péremption et importer une photo.',
            tech: 'Validation React Hook Form + Zod suivie de la création du produit et de l’initialisation automatique dans StockDepot.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.08',
            title: 'Module Caisse Enregistreuse, Ventes Comptoir & Tickets (/ventes)',
            fileName: 'uasz_hd_08_vendeur_ventes.png',
            role: 'Vendeur Comptoir et Administrateur.',
            desc: 'Récapitule les recettes comptoir en FCFA, ventile les encaissements par canal (Espèces, Wave, Orange Money), permet d’enregistrer une vente rapide et édite les tickets officiels REC-XXXX.',
            tech: 'Exécute prisma.$transaction sur POST /api/mouvements avec blocage immédiat (HTTP 400) si le stock du dépôt est insuffisant.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.09',
            title: 'Espace Gestionnaire de Stock — Tableau de Bord Logistique',
            fileName: 'uasz_hd_09_gestionnaire_dashboard.png',
            role: 'Gestionnaire de Stock (gestionnaire@stockpro.sn — Charte Bleu Royal & 10 rubriques logistiques).',
            desc: 'Présente le volume global stocké (2 500 unités), les raccourcis métier (Nouvelle Entrée, Nouveau Produit, Ajustement, Fournisseurs), les articles prioritaires à commander et l’état des trois dépôts de Ziguinchor (Tilène, Boutout, Escale).',
            tech: 'Rendu par GestionnaireDashboard connecté aux agrégations multi-sites Prisma.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.10',
            title: 'État Consolidé des Stocks Multi-Dépôts & Valorisation (/stock)',
            fileName: 'uasz_hd_10_stock_depots.png',
            role: 'Gestionnaire de Stock, Administrateur et Vendeur (consultation disponibilité).',
            desc: 'Vue analytique et filtrable affichant la répartition exacte de chaque référence par entrepôt, son statut par rapport au seuil minimal et la valeur financière immobilisée en FCFA.',
            tech: 'Exploite les relations Produit <-> StockDepot <-> Depot via GET /api/stock.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.11',
            title: 'Journal d’Audit des Mouvements Physiques (/mouvements)',
            fileName: 'uasz_hd_11_mouvements.png',
            role: 'Gestionnaire de Stock et Administrateur.',
            desc: 'Trace chronologiquement toutes les Entrées, Sorties, Ajustements d’inventaire et Transferts avec la date, l’opérateur responsable, la quantité signée, le dépôt et le motif.',
            tech: 'Journal immuable en base relationnelle garantissant une piste d’audit comptable complète.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.12',
            title: 'Transferts Inter-Dépôts Atomiques (/transferts)',
            fileName: 'uasz_hd_12_transferts.png',
            role: 'Gestionnaire de Stock et Administrateur.',
            desc: 'Permet d’acheminer des lots entre l’Entrepôt Central Boutout, le Dépôt Tilène et le Magasin Principal Escale avec numéro de bordereau (TRF-2026-XXXX) et suivi des trajets inter-sites.',
            tech: 'Transaction atomique débitant le dépôt source et créditant simultanément le dépôt destination.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.13',
            title: 'Gestion des Entrepôts et Magasins de Stockage (/depots)',
            fileName: 'uasz_hd_13_depots.png',
            role: 'Administrateur et Gestionnaire de Stock.',
            desc: 'Administre les sites géographiques de la quincaillerie à Ziguinchor, leur adresse, leur statut opérationnel et le volume d’articles hébergés dans chacun.',
            tech: 'Connecté aux endpoints sécurisés GET, POST et PUT /api/depots.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.14',
            title: 'Classification par Familles et Sous-Familles (/categories)',
            fileName: 'uasz_hd_14_categories.png',
            role: 'Administrateur, Gestionnaire de Stock, Vendeur et Client.',
            desc: 'Structure le catalogue en grandes familles techniques du bâtiment (Matériaux, Plomberie, Électricité, Peinture, Outillage, Fixations) et sous-familles associées.',
            tech: 'Relation hiérarchique Famille -> SousFamille -> Produit gérée via /api/produits/familles.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.15',
            title: 'Annuaire et Gestion des Fournisseurs Agréés (/fournisseurs)',
            fileName: 'uasz_hd_15_fournisseurs_annuaire.png',
            role: 'Administrateur, Gestionnaire de Stock et Gestionnaire des Commandes.',
            desc: 'Répertoire des partenaires industriels (SOCOCIM, CMC, Dangote Cement, Seigneurie Peintures, Africaine de PVC) avec contacts directs (+221) et accès à leurs bons de commande.',
            tech: 'Interfacé avec /api/fournisseurs et validé par schémas Zod.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.16',
            title: 'Espace Gestionnaire des Commandes — Tour de Contrôle Achats',
            fileName: 'uasz_hd_16_commandes_dashboard.png',
            role: 'Gestionnaire des Commandes (commandes@stockpro.sn — Charte Violette & 6 menus).',
            desc: 'Affiche les KPIs du pipeline d’approvisionnement (En attente, En préparation, Livrées & Soldées, montant total de 2 180 000 FCFA), les filtres rapides et les actions de validation et paiement Wave/OM.',
            tech: 'Propulsé par CommandesDashboard.tsx et protégé par RBAC serveur.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.17',
            title: 'Gestion des Bons de Commande Fournisseurs & Export PDF (/commandes)',
            fileName: 'uasz_hd_17_bons_commande.png',
            role: 'Administrateur, Gestionnaire des Commandes et Gestionnaire de Stock.',
            desc: 'Gère le cycle complet des commandes fournisseurs multi-lignes, l’édition du bon officiel en PDF et la réception physique incrémentant automatiquement les stocks.',
            tech: 'Génération PDF dynamique via PDFKit et mise à jour transactionnelle StockDepot au statut RECU.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.18',
            title: 'Portail Fournisseur Partenaire B2B Exclusif',
            fileName: 'uasz_hd_18_fournisseur_portail.png',
            role: 'Fournisseur Partenaire (Charte Ambre & menu B2B restreint à 4 rubriques).',
            desc: 'Offre au fournisseur une visibilité en direct sur les niveaux de stock et ruptures de ses seuls articles déposés à Ziguinchor ainsi que le suivi de ses commandes reçues.',
            tech: 'Isolation stricte des données par filtrage sur le fournisseurId rattaché au compte connecté.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.19',
            title: 'Espace Client BTP — Boutique Express en Ligne',
            fileName: 'uasz_hd_19_client_dashboard.png',
            role: 'Client BTP / Entrepreneur de chantier (client@gmail.com — Charte Bleu Océan & 4 menus).',
            desc: 'Permet au client de consulter ses statistiques d’achats, rechercher rapidement des matériaux de construction, vérifier les disponibilités en direct et régler par Wave ou Orange Money.',
            tech: 'Verrouillage complet de toutes les routes internes d’administration et de coûts d’achat.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.20',
            title: 'Catalogue Public & Tarifs — Vue Client BTP (/produits)',
            fileName: 'uasz_hd_20_client_catalogue.png',
            role: 'Client BTP parcourant les rayons en ligne.',
            desc: 'Présente la grille illustrée des matériaux avec tarifs publics TTC en FCFA et achat mobile direct, sans aucun bouton d’édition ou de suppression interne.',
            tech: 'Rendu adaptatif sécurisé selon user.role === Role.USER.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.21',
            title: 'Module Avis Clients, Réponses Vendeur & Gestion des Litiges (/litiges-avis)',
            fileName: 'uasz_hd_21_avis_litiges.png',
            role: 'Client (dépôt), Vendeur (réponse), Gest. Commandes et Administrateur (résolution).',
            desc: 'Centralise les notes sur 5 étoiles, les commentaires vérifiés, les réponses commerciales et l’instruction des dossiers de litiges par niveau de priorité.',
            tech: 'Connecté aux routes /api/avis et /api/litiges.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.22',
            title: 'Centre de Rapports Analytiques & Exports PDF / Excel (/rapports)',
            fileName: 'uasz_hd_22_rapports.png',
            role: 'Administrateur et Gestionnaire de Stock.',
            desc: 'Fournit les synthèses financières, taux de rotation par catégorie et boutons d’exportation officielle d’inventaire au format Excel (.xlsx) et PDF.',
            tech: 'Généré côté serveur via ExcelJS et PDFKit sur /api/rapports/*.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.23',
            title: 'Administration des Comptes Utilisateurs & Validation RBAC (/utilisateurs)',
            fileName: 'uasz_hd_23_utilisateurs.png',
            role: 'Strictement réservé à l’Administrateur.',
            desc: 'Liste tous les comptes, permet d’activer en un clic les inscriptions en attente, d’attribuer les 6 rôles métiers et de suspendre un accès.',
            tech: 'Protégé par authenticateJWT + requireRole("ADMIN") avec exclusion systématique des hash de mots de passe.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.24',
            title: 'Paramètres Système, QR Code Officiel & Mobile Money (/parametres)',
            fileName: 'uasz_hd_24_parametres.png',
            role: 'Strictement réservé à l’Administrateur.',
            desc: 'Réunit en 4 onglets l’identité légale de la quincaillerie, l’affiche QR Code officielle haute résolution téléchargeable, les règles globales d’alertes et la configuration Wave / Orange Money.',
            tech: 'Encodage QR vectoriel via la bibliothèque qrcode.',
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.25',
            title: 'Adaptation Mobile Responsive sur Smartphone (Format Tactile 430 px)',
            fileName: 'uasz_hd_25_responsive_mobile.png',
            role: 'Tous les acteurs en mobilité (dépôt, comptoir ou chantier) sur smartphone 4G/Wi-Fi.',
            desc: 'Démontre le repli automatique des grilles sans aucun débordement horizontal et le remplacement de la barre latérale fixe par un bouton menu tiroir tactile.',
            tech: 'Media queries CSS responsives (@media max-width: 1024px / 640px).',
            imgW: 235,
            imgH: 470,
          }),
          pageBreak(),

          ...annexeInterface({
            code: 'Capture A.26',
            title: 'Portail Technique Interactif OpenAPI 3.0 / Swagger UI (/api-docs)',
            fileName: 'uasz_hd_26_swagger_openapi.png',
            role: 'Développeurs, auditeurs techniques et membres du jury.',
            desc: 'Expose de manière interactive toutes les routes RESTful (Authentification, Produits, Mouvements, Commandes, Alertes, Wave), leurs schémas JSON et le test direct avec jeton Bearer JWT.',
            tech: 'Propulsé par swagger-ui-express à partir du contrat backend/openapi.yaml.',
          }),
        ],
      },
    ],
  });

  const buffer = await Packer.toBuffer(doc);
  for (const outPath of OUTPUT_PATHS) {
    try {
      fs.mkdirSync(path.dirname(outPath), { recursive: true });
      fs.writeFileSync(outPath, buffer);
      console.log(`Saved exact UASZ report (${Math.round(buffer.length / 1024)} KB) -> ${outPath}`);
    } catch (err) {
      console.warn(`Could not write to ${outPath}:`, err.message);
    }
  }
  console.log('EXACT OFFICIAL UASZ TEMPLATE REPORT GENERATED SUCCESSFULLY!');
}

buildExactUASZReport().catch((err) => {
  console.error(err);
  process.exit(1);
});
