const fs = require('fs');
const path = require('path');
const { execSync } = require('child_process');
const JSZip = require('jszip');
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
  Footer,
  PageNumber,
  TableOfContents,
  BorderStyle,
  ShadingType,
  VerticalAlign,
  HeightRule,
} = require('docx');

const CAPTURES_DIR = 'C:\\Users\\user\\.gemini\\antigravity\\brain\\cb530461-57ab-4f21-a95a-a1bdd799d3dd\\captures';
const UASZ_LOGO_PATH = path.join(__dirname, 'temp_docx_extract', 'word', 'media', 'image1.jpeg');

const OUTPUT_PATHS = [
  'C:\\Users\\user\\Desktop\\Rapport_Stage_UASZ_StockPro_10sur10_Verifie.docx',
  'C:\\Users\\user\\Desktop\\Rapport_Stage_UASZ_StockPro_Complet.docx',
  'C:\\Users\\user\\Desktop\\Rapport_Stage_UASZ_StockPro_Final.docx',
  'C:\\Users\\user\\Downloads\\Rapport_Stage_UASZ_StockPro_10sur10_Verifie.docx',
  'C:\\Users\\user\\Downloads\\Rapport_Stage_UASZ_StockPro_Complet.docx',
  'C:\\Users\\user\\.gemini\\antigravity\\scratch\\stockpro-ziguinchor\\Rapport_Stage_UASZ_StockPro_Ziguinchor.docx',
  'C:\\Users\\user\\.gemini\\antigravity\\brain\\cb530461-57ab-4f21-a95a-a1bdd799d3dd\\Rapport_Stage_UASZ_StockPro_10sur10_Verifie.docx',
];

// ═══════════════════════════════════════════════════════════════════════════
// MODÈLE OFFICIEL UASZ — GRANDES ÉCRITURES LISIBLES (14 pt), ZÉRO ROUGE (fr-FR),
// 1 PAGE DÉDIÉE PLEINE LARGEUR (650 px) POUR CHAQUE DIAGRAMME & CHAQUE CAPTURE
// ═══════════════════════════════════════════════════════════════════════════

const FONT = 'Times New Roman';
const COLOR_TEXT = '0F1115'; // Noir académique strict (aucune écriture rouge)

function h1(text) {
  return new Paragraph({
    children: [new TextRun({ text, bold: true, size: 36, color: COLOR_TEXT, font: FONT })],
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 240, after: 150, line: 340 },
    border: {
      bottom: { color: '000000', space: 5, style: BorderStyle.SINGLE, size: 10 },
    },
  });
}

function h2(text) {
  return new Paragraph({
    children: [new TextRun({ text, bold: true, size: 31, color: COLOR_TEXT, font: FONT })],
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 200, after: 100, line: 330 },
  });
}

function h3(text) {
  return new Paragraph({
    children: [new TextRun({ text, bold: true, size: 29, color: COLOR_TEXT, font: FONT })],
    heading: HeadingLevel.HEADING_3,
    spacing: { before: 140, after: 90, line: 320 },
  });
}

function p(text, bold = false, lineSpacing = 340) {
  return new Paragraph({
    children: [new TextRun({ text, bold, size: 28, color: COLOR_TEXT, font: FONT })],
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 115, line: lineSpacing },
  });
}

function pLead(prefix, text, lineSpacing = 330) {
  return new Paragraph({
    children: [
      new TextRun({ text: prefix + ' ', bold: true, size: 28, color: COLOR_TEXT, font: FONT }),
      new TextRun({ text, size: 28, color: COLOR_TEXT, font: FONT }),
    ],
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 110, line: lineSpacing },
  });
}

function bullet(text, boldPrefix = '', lineSpacing = 325) {
  const children = [];
  if (boldPrefix) {
    children.push(new TextRun({ text: boldPrefix + ' ', bold: true, size: 27, color: COLOR_TEXT, font: FONT }));
  }
  children.push(new TextRun({ text, size: 27, color: COLOR_TEXT, font: FONT }));
  return new Paragraph({
    children,
    bullet: { level: 0 },
    alignment: AlignmentType.JUSTIFIED,
    spacing: { after: 85, line: lineSpacing },
  });
}

function pageBreak() {
  return new Paragraph({ children: [new PageBreak()] });
}

// Tableau académique à grandes écritures (12 pt - 12,5 pt) et filets noirs propres
function academicTable(headers, rows, colWidthsPercent = null, fontSizeHalfPt = 24) {
  const borderSpec = { style: BorderStyle.SINGLE, size: 6, color: '000000' };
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
          margins: { top: 95, bottom: 95, left: 105, right: 105 },
          children: [
            new Paragraph({
              alignment: AlignmentType.CENTER,
              spacing: { line: 270 },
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
            margins: { top: 85, bottom: 85, left: 100, right: 100 },
            children: [
              new Paragraph({
                alignment: AlignmentType.LEFT,
                spacing: { line: 265 },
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
    margins: { top: 90, bottom: 130 },
  });
}

// CHAQUE DIAGRAMME SUR SA PROPRE PAGE DÉDIÉE EN TRÈS GRAND FORMAT (650 px)
function fullPageDiagram({ num, title, fileName, caption, goal, reading, impl, imgW = 650, imgH = 400 }) {
  const filePath = path.join(CAPTURES_DIR, fileName);
  const borderSpec = { style: BorderStyle.SINGLE, size: 6, color: '000000' };
  const imgBuffer = fs.existsSync(filePath) ? fs.readFileSync(filePath) : null;

  return [
    h3(`Diagramme ${num} — ${title}`),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              shading: { fill: 'FFFFFF', type: ShadingType.CLEAR, color: 'auto' },
              borders: { top: borderSpec, bottom: borderSpec, left: borderSpec, right: borderSpec },
              margins: { top: 55, bottom: 55, left: 55, right: 55 },
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: imgBuffer
                    ? [new ImageRun({ data: imgBuffer, type: 'png', transformation: { width: imgW, height: imgH } })]
                    : [new TextRun({ text: caption, italics: true, size: 26, font: FONT })],
                }),
              ],
            }),
          ],
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 65, after: 110 },
      children: [new TextRun({ text: caption, bold: true, italics: true, size: 25, color: COLOR_TEXT, font: FONT })],
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              shading: { fill: 'F8FAFC', type: ShadingType.CLEAR, color: 'auto' },
              borders: {
                top: borderSpec,
                bottom: borderSpec,
                left: { style: BorderStyle.SINGLE, size: 18, color: '14532D' },
                right: borderSpec,
              },
              margins: { top: 100, bottom: 100, left: 130, right: 130 },
              children: [
                new Paragraph({
                  alignment: AlignmentType.JUSTIFIED,
                  spacing: { after: 75, line: 300 },
                  children: [
                    new TextRun({ text: '• Objectif du diagramme : ', bold: true, size: 26, color: COLOR_TEXT, font: FONT }),
                    new TextRun({ text: goal, size: 26, color: COLOR_TEXT, font: FONT }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.JUSTIFIED,
                  spacing: { after: 75, line: 300 },
                  children: [
                    new TextRun({ text: '• Lecture détaillée : ', bold: true, size: 26, color: COLOR_TEXT, font: FONT }),
                    new TextRun({ text: reading, size: 26, color: COLOR_TEXT, font: FONT }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.JUSTIFIED,
                  spacing: { after: 10, line: 300 },
                  children: [
                    new TextRun({ text: '• Implémentation dans StockPro : ', bold: true, size: 26, color: COLOR_TEXT, font: FONT }),
                    new TextRun({ text: impl, size: 26, color: COLOR_TEXT, font: FONT }),
                  ],
                }),
              ],
            }),
          ],
        }),
      ],
    }),
  ];
}

// CHAQUE CAPTURE D'INTERFACE SUR SA PROPRE PAGE DÉDIÉE EN TRÈS GRAND FORMAT (650 px)
function fullPageCapture({ num, title, fileName, figNum, role, desc, tech, imgW = 650, imgH = 406 }) {
  const filePath = path.join(CAPTURES_DIR, fileName);
  const borderSpec = { style: BorderStyle.SINGLE, size: 6, color: '000000' };
  const imgBuffer = fs.existsSync(filePath) ? fs.readFileSync(filePath) : null;
  const caption = `Figure ${figNum} : ${title}`;

  return [
    h3(`Interface ${num} — ${title}`),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              shading: { fill: 'FFFFFF', type: ShadingType.CLEAR, color: 'auto' },
              borders: { top: borderSpec, bottom: borderSpec, left: borderSpec, right: borderSpec },
              margins: { top: 50, bottom: 50, left: 50, right: 50 },
              children: [
                new Paragraph({
                  alignment: AlignmentType.CENTER,
                  children: imgBuffer
                    ? [new ImageRun({ data: imgBuffer, type: 'png', transformation: { width: imgW, height: imgH } })]
                    : [new TextRun({ text: caption, italics: true, size: 26, font: FONT })],
                }),
              ],
            }),
          ],
        }),
      ],
    }),
    new Paragraph({
      alignment: AlignmentType.CENTER,
      spacing: { before: 65, after: 105 },
      children: [new TextRun({ text: caption, bold: true, italics: true, size: 25, color: COLOR_TEXT, font: FONT })],
    }),
    new Table({
      width: { size: 100, type: WidthType.PERCENTAGE },
      rows: [
        new TableRow({
          children: [
            new TableCell({
              shading: { fill: 'F8FAFC', type: ShadingType.CLEAR, color: 'auto' },
              borders: {
                top: borderSpec,
                bottom: borderSpec,
                left: { style: BorderStyle.SINGLE, size: 18, color: '000000' },
                right: borderSpec,
              },
              margins: { top: 100, bottom: 100, left: 130, right: 130 },
              children: [
                new Paragraph({
                  alignment: AlignmentType.JUSTIFIED,
                  spacing: { after: 75, line: 300 },
                  children: [
                    new TextRun({ text: '• Profil & Rôle métier : ', bold: true, size: 26, color: COLOR_TEXT, font: FONT }),
                    new TextRun({ text: role, size: 26, color: COLOR_TEXT, font: FONT }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.JUSTIFIED,
                  spacing: { after: 75, line: 300 },
                  children: [
                    new TextRun({ text: '• Description visuelle & fonctionnelle : ', bold: true, size: 26, color: COLOR_TEXT, font: FONT }),
                    new TextRun({ text: desc, size: 26, color: COLOR_TEXT, font: FONT }),
                  ],
                }),
                new Paragraph({
                  alignment: AlignmentType.JUSTIFIED,
                  spacing: { after: 10, line: 300 },
                  children: [
                    new TextRun({ text: '• Fonctionnement technique & sécurité : ', bold: true, size: 26, color: COLOR_TEXT, font: FONT }),
                    new TextRun({ text: tech, size: 26, color: COLOR_TEXT, font: FONT }),
                  ],
                }),
              ],
            }),
          ],
        }),
      ],
    }),
  ];
}

function codeBlock(lines) {
  const borderSpec = { style: BorderStyle.SINGLE, size: 6, color: '000000' };
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [
      new TableRow({
        children: [
          new TableCell({
            shading: { fill: 'F8F9FA', type: ShadingType.CLEAR, color: 'auto' },
            borders: { top: borderSpec, bottom: borderSpec, left: borderSpec, right: borderSpec },
            margins: { top: 100, bottom: 100, left: 125, right: 125 },
            children: lines.map(
              (line) =>
                new Paragraph({
                  spacing: { after: 30, line: 260 },
                  children: [new TextRun({ text: line, font: 'Consolas', size: 23, color: COLOR_TEXT, noProof: true })],
                })
            ),
          }),
        ],
      }),
    ],
  });
}

async function buildDefinitiveUASZReport() {
  const noBorder = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const borderBlack = { style: BorderStyle.SINGLE, size: 6, color: '000000' };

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
            transformation: { width: 130, height: 125 },
          }),
        ],
      })
    );
  }

  const emptyJuryRow = () =>
    new TableRow({
      height: { value: 500, rule: HeightRule.ATLEAST },
      children: [0, 1, 2, 3].map(
        () =>
          new TableCell({
            width: { size: 25, type: WidthType.PERCENTAGE },
            borders: { top: borderBlack, bottom: borderBlack, left: borderBlack, right: borderBlack },
            children: [new Paragraph({ children: [new TextRun({ text: '', size: 24, font: FONT })] })],
          })
      ),
    });

  const doc = new Document({
    styles: {
      default: {
        document: {
          run: { font: FONT, size: 28, color: COLOR_TEXT },
        },
      },
    },
    sections: [
      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 1 : PAGE DE GARDE OFFICIELLE UASZ IDENTIQUE AU MODÈLE FOURNI
      // ═══════════════════════════════════════════════════════════════════════
      {
        properties: {
          page: {
            margin: { top: 1180, right: 1200, bottom: 1100, left: 1200 },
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
                size: 40,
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
            spacing: { after: 150, line: 290 },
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
                        spacing: { line: 340, after: 25 },
                        children: [new TextRun({ text: 'Présenté et soutenu par', bold: true, size: 25, color: COLOR_TEXT, font: FONT })],
                      }),
                      new Paragraph({
                        bullet: { level: 0 },
                        spacing: { line: 340, after: 25 },
                        children: [new TextRun({ text: '202300449  Mame Diarra NDIAYE', bold: true, size: 25, color: COLOR_TEXT, font: FONT })],
                      }),
                      new Paragraph({
                        bullet: { level: 0 },
                        spacing: { line: 340 },
                        children: [new TextRun({ text: '202101544  Mame Faty DIOP', bold: true, size: 25, color: COLOR_TEXT, font: FONT })],
                      }),
                    ],
                  }),
                  new TableCell({
                    width: { size: 38, type: WidthType.PERCENTAGE },
                    borders: { top: noBorder, bottom: noBorder, left: noBorder, right: noBorder },
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { line: 340, after: 25 },
                        children: [new TextRun({ text: 'Encadrant/Maître de stage', bold: true, size: 25, color: COLOR_TEXT, font: FONT })],
                      }),
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        spacing: { line: 340 },
                        children: [new TextRun({ text: 'M. NIANG', bold: true, size: 26, color: COLOR_TEXT, font: FONT })],
                      }),
                    ],
                  }),
                ],
              }),
            ],
          }),

          new Paragraph({
            spacing: { before: 140, after: 60 },
            children: [new TextRun({ text: 'Membres du jury :', bold: true, size: 25, color: COLOR_TEXT, font: FONT })],
          }),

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
                          children: [new TextRun({ text: col, bold: true, size: 25, color: COLOR_TEXT, font: FONT })],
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
            spacing: { before: 150 },
            children: [new TextRun({ text: 'Année universitaire : 2025-2026', bold: true, size: 28, color: COLOR_TEXT, font: FONT })],
          }),
        ],
      },

      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 2 : CORPS DU RAPPORT — GRANDES ÉCRITURES (14 pt), PLEINE LARGEUR
      // 1 DIAGRAMME PAR PAGE + 1 CAPTURE PAR PAGE, ZÉRO ÉCRITURE ROUGE
      // ═══════════════════════════════════════════════════════════════════════
      {
        properties: {
          page: {
            margin: { top: 920, right: 860, bottom: 920, left: 860 },
            pageNumbers: { start: 1 },
          },
        },
        footers: {
          default: new Footer({
            children: [
              new Paragraph({
                alignment: AlignmentType.CENTER,
                children: [
                  new TextRun({ children: [PageNumber.CURRENT], size: 24, color: COLOR_TEXT, font: FONT }),
                ],
              }),
            ],
          }),
        },
        children: [
          // ───────────────────────────────────────────────────────────────────
          // REMERCIEMENTS (1 PAGE)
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
          // RÉSUMÉ TECHNIQUE (1 PAGE)
          // ───────────────────────────────────────────────────────────────────
          h1('Résumé technique'),
          pLead('Contexte :', 'À Ziguinchor et en Casamance, l’essor rapide des chantiers de Bâtiment et Travaux Publics (BTP) intensifie l’activité des quincailleries réparties entre un magasin principal de vente au comptoir et plusieurs dépôts périphériques de stockage. La gestion traditionnelle sur cahiers ou feuilles isolées provoque des ruptures imprévues sur les matériaux critiques (ciment, fers à béton, tuyaux PVC), des pertes par péremption (peintures, colles), des écarts de caisse et une absence de séparation des accès informatiques.'),
          pLead('Mission principale :', 'Concevoir, développer, tester et déployer la plateforme web Full-Stack « StockPro Ziguinchor ». L’application offre six interfaces métiers strictement différenciées (Administrateur, Gestionnaire de Stock, Vendeur Comptoir, Gestionnaire des Commandes, Fournisseur Partenaire et Client BTP), permet l’ajout collaboratif de nouveaux produits (y compris par le Vendeur Comptoir), garantit la déduction atomique des stocks en caisse, intègre un Centre des Alertes proactif, génère des étiquettes QR Code / PDF / Excel et prend en charge les paiements mobiles Wave et Orange Money.'),
          pLead('Stack technique :', 'Application monopage React 18, TypeScript 5, Vite 5, TanStack React Query v5, Recharts et Lucide React côté présentation ; API RESTful Node.js, Express.js, TypeScript, Prisma ORM (transactions ACID sur SQLite 3 / PostgreSQL), sécurité JWT + Bcrypt + Helmet + Zod, documentation OpenAPI 3.0 (Swagger), suite de 26 tests automatisés Vitest & Supertest et déploiement Cloud unifié (Vercel Node 22 & Docker).'),
          pLead('Méthode de gestion de projet :', 'Conduite Agile hybride Scrum / Kanban structurée en quatre sprints de deux semaines (8 semaines), jalonnée de revues régulières avec notre encadrant M. NIANG et d’un suivi de versions sur dépôt Git.'),
          pLead('Mots-clés :', 'Génie Logiciel, Gestion de Stock Multi-Dépôts, Quincaillerie, RBAC 6 Rôles, Transactions ACID, Alertes Proactives, React 18, TypeScript, Express, Prisma ORM, Vitest, Ziguinchor.'),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // GLOSSAIRE ET SIGLES + SOMMAIRE
          // ───────────────────────────────────────────────────────────────────
          h1('Glossaire et sigles'),
          academicTable(
            ['Sigle / Terme', 'Signification et définition dans le projet'],
            [
              ['ACID', 'Atomicité, Cohérence, Isolation, Durabilité — Garantie transactionnelle empêchant tout stock négatif ou incohérent.'],
              ['API REST', 'Interface de programmation applicative RESTful échangeant des ressources JSON normalisées sur HTTPS.'],
              ['BTP', 'Bâtiment et Travaux Publics — Secteur d’activité principal des clients et partenaires de la quincaillerie.'],
              ['EAN-13', 'Standard international de code-barres commercial identifiant chaque article (préfixe 604 au Sénégal).'],
              ['FCFA (XOF)', 'Franc de la Communauté Financière Africaine — Devise monétaire des stocks, commandes et ventes.'],
              ['GL', 'Génie Logiciel — Méthodes, architectures, modélisations UML et tests appliqués au projet.'],
              ['JWT', 'JSON Web Token — Jeton signé d’authentification sans état portant l’identité et le rôle métier actif.'],
              ['KPI', 'Key Performance Indicator — Indicateur clé de performance affiché sur les tableaux de bord.'],
              ['MLD', 'Modèle Logique de Données — Schéma relationnel normalisé définissant les tables, clés primaires et étrangères.'],
              ['OM', 'Orange Money — Solution de paiement mobile opérée au Sénégal, prise en charge aux côtés de Wave.'],
              ['OpenAPI / Swagger', 'Spécification standardisée documentant et testant interactivement toutes les routes sur /api-docs.'],
              ['ORM', 'Object-Relational Mapping — Couche d’accès fortement typée reliant TypeScript à la base via Prisma.'],
              ['RBAC', 'Role-Based Access Control — Contrôle d’accès restreignant menus et routes selon les 6 profils métiers.'],
              ['SPA', 'Single Page Application — Application web fluide chargée dynamiquement sans rechargement de page.'],
              ['UASZ', 'Université Assane Seck de Ziguinchor.'],
              ['UML', 'Unified Modeling Language — Langage normalisé de modélisation graphique orientée objet (14 diagrammes).'],
            ],
            [24, 76]
          ),

          pageBreak(),

          h1('Table des matières'),
          new TableOfContents('Table des matières', {
            hyperlink: true,
            headingStyleRange: '1-3',
          }),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // INTRODUCTION
          // ───────────────────────────────────────────────────────────────────
          h1('Introduction'),
          h2('1. Contexte du projet'),
          p('Carrefour économique majeur de la Casamance, la ville de Ziguinchor connaît une expansion soutenue des chantiers résidentiels, commerciaux et d’infrastructures publiques. Au cœur de cet écosystème, les quincailleries générales assurent l’approvisionnement quotidien des entrepreneurs de BTP, maçons, plombiers, peintres, électriciens et ménages. Sur le terrain, une quincaillerie s’appuie généralement sur plusieurs sites complémentaires : un magasin principal de vente au comptoir en centre-ville (quartier Escale) et un ou plusieurs dépôts de stockage massif en périphérie (zones de Boutout et du marché Tilène). Toutefois, la gestion des stocks et des ventes demeure très souvent assurée manuellement sur des carnets papier ou des feuilles de calcul isolées.'),

          h2('2. Problématique technique'),
          p('Cette gestion fragmentée entraîne des dysfonctionnements techniques et financiers majeurs : écarts permanents entre le stock théorique et le stock physique réel, ruptures brutales sur les matériaux à forte rotation (ciment SOCOCIM 50 kg, fers à béton, tuyaux PVC), pertes financières liées au dépassement des dates de péremption (peintures, colles), lenteur de facturation au comptoir et absence totale d’isolation des droits informatiques entre employés, fournisseurs et clients.'),
          p('La problématique technique centrale à laquelle répond ce projet s’énonce ainsi : « Comment concevoir, sécuriser et déployer une plateforme web multi-dépôts offrant à chaque acteur métier sa propre interface dédiée, tout en garantissant l’atomicité temps réel des mouvements de stock, l’ajout collaboratif de produits, la détection proactive des alertes et l’intégration des paiements mobiles locaux ? »', true),

          h2('3. Objectif du rapport'),
          p('L’objectif du présent rapport est de démontrer comment nous avons appliqué de bout en bout les bonnes pratiques du Génie Logiciel pour concevoir, réaliser et valider « StockPro Ziguinchor » : analyse rigoureuse des exigences, modélisation UML complète en 14 diagrammes normalisés, architecture 3-Tiers en TypeScript, contrôle d’accès RBAC à six profils distincts, validation automatisée par 26 tests unitaires et d’intégration (Vitest / Supertest) et déploiement Cloud unifié.'),

          h2('4. Annonce du plan'),
          bullet('présente le contexte Génie Logiciel, la méthodologie Agile Scrum/Kanban, l’assurance qualité, la justification des choix techniques et la répartition des rôles entre les deux étudiantes.', '(1) Environnement et gestion de projet (Chapitre 1) :'),
          bullet('expose le cahier des charges, les besoins fonctionnels et non fonctionnels, les sept diagrammes UML d’analyse (chacun sur sa page dédiée), les User Stories et les contraintes.', '(2) Méthodes et spécification des besoins (Chapitre 2) :'),
          bullet('détaille l’architecture logicielle, les Design Patterns, le Modèle Logique de Données et les six diagrammes UML de conception Génie Logiciel (chacun sur sa page dédiée).', '(3) Réalisation conceptuelle du système (Chapitre 3) :'),
          bullet('présente les outils, les algorithmes transactionnels, la gestion des exceptions, l’intégralité des 26 interfaces expliquées en pleine page ainsi que les résultats des tests.', '(4) Implémentation et résultats de validation (Chapitre 4) :'),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 1 : GESTION DE PROJET ET APPROCHE MÉTHODOLOGIQUE
          // ───────────────────────────────────────────────────────────────────
          h1('1. Gestion de projet et approche méthodologique'),
          h2('1.1 Contexte technique du projet en Génie Logiciel'),
          p('Un système de gestion des stocks multi-dépôts et d’encaissement comptoir constitue une application critique : deux ventes simultanées ne doivent jamais engendrer un stock négatif, et chaque utilisateur ne doit voir et manipuler que les ressources autorisées par sa fonction. Ce projet exigeait donc une rigueur d’ingénierie fondée sur l’atomicité transactionnelle (ACID), le typage statique strict et l’automatisation des tests.'),

          h2('1.2 Méthodologie : Agile (Scrum / Kanban), rituels et gestion de backlog'),
          p('Pour livrer incrémentalement une solution opérationnelle tout en intégrant rapidement les orientations de M. NIANG, nous avons adopté une démarche Agile combinant Scrum (4 Sprints de deux semaines) et un tableau Kanban (colonnes À faire, En cours, En validation, Terminé). Nos rituels ont compris le Sprint Planning en début de quinzaine, un point de synchronisation régulier au sein du binôme et une revue de démonstration exécutable en fin de chaque sprint.'),

          academicTable(
            ['Sprint', 'Durée', 'Objectifs du Backlog et livrables validés'],
            [
              ['Sprint 1', 'Semaines 1 – 2', 'Enquête terrain à Ziguinchor, rédaction du cahier des charges, modélisation UML complète et schéma Prisma.'],
              ['Sprint 2', 'Semaines 3 – 4', 'Développement API Express, authentification JWT/Bcrypt, RBAC 6 rôles, gestion multi-dépôts et catalogue.'],
              ['Sprint 3', 'Semaines 5 – 6', 'Caisse Vendeur ACID, permission d’ajout produit Vendeur, Centre des Alertes refondu et paiement Wave/OM.'],
              ['Sprint 4', 'Semaines 7 – 8', 'Séparation complète des 6 interfaces métiers, 26 tests Vitest/Supertest (100 %) et déploiement Cloud unifié.'],
            ],
            [16, 18, 66]
          ),

          pageBreak(),

          // DIAGRAMME 01 — PLEINE PAGE DÉDIÉE
          ...fullPageDiagram({
            num: '01',
            title: 'Planification Agile Scrum & Suivi Kanban (4 Sprints)',
            fileName: 'uasz_diag_01_scrum_kanban.png',
            caption: 'Figure 1 : Planification Agile Scrum et progression incrémentale des 4 Sprints sur 8 semaines.',
            goal: 'Illustrer l’organisation temporelle et incrémentale du projet en quatre itérations de deux semaines.',
            reading: 'Chaque bloc correspond à un Sprint livrant une brique fonctionnelle vérifiable : de l’analyse UML et base Prisma (Sprint 1) jusqu’aux 6 interfaces métiers dédiées, aux 26 tests automatisés et au déploiement Cloud (Sprint 4).',
            impl: 'Suivi assuré par tableau Kanban partagé et gestion de versions Git avec commits atomiques conventionnels.',
            imgW: 650,
            imgH: 272,
          }),

          pageBreak(),

          h2('1.3 Qualité exigée : couverture de tests, dette technique et normes de codage'),
          bullet('26 tests automatisés (unitaires et d’intégration HTTP sous Vitest et Supertest) valident 100 % des services critiques : authentification JWT, création produit par l’Administrateur et le Vendeur, rejet HTTP 403 des clients, mouvements ACID, moteur d’alertes et passerelle Wave.', 'Couverture de tests :'),
          bullet('Utilisation stricte de TypeScript côté React et côté Express, centralisation des intercepteurs JWT Axios et factorisation des grilles CSS responsives.', 'Maîtrise de la dette technique :'),
          bullet('Validation systématique des entrées via schémas Zod, contrat formel OpenAPI 3.0 (Swagger) maintenu à jour et séparation rigoureuse entre routes, middlewares et services.', 'Normes de codage :'),

          h2('1.4 Justification des choix technologiques et évolution de la stack'),
          p('Lors de la réflexion préliminaire autour du projet, une piste classique Angular + Spring Boot avait été envisagée. Après analyse pragmatique des contraintes matérielles, du calendrier de 8 semaines et des besoins temps réel, nous avons retenu et implémenté intégralement une stack unifiée TypeScript Full-Stack (React 18 + Node.js / Express + Prisma ORM) : cette évolution nous a permis d’unifier le langage entre le client et le serveur, de diviser par trois l’empreinte mémoire en développement local, d’accélérer les itérations Agile et de bénéficier du typage transactionnel automatique de Prisma.'),
          academicTable(
            ['Couche', 'Stack réellement implémentée', 'Piste écartée', 'Justification technique du choix final'],
            [
              ['Présentation', 'React 18 + TypeScript + Vite 5', 'Angular', 'Légèreté des composants par rôle, cache TanStack Query v5 et démarrage instantané sous Vite.'],
              ['Métier / API', 'Node.js + Express + TypeScript', 'Spring Boot (Java)', 'Unification complète TypeScript Full-Stack, rapidité E/S JSON et faible consommation RAM.'],
              ['Persistance', 'Prisma ORM (SQLite 3 / PostgreSQL)', 'JPA / Hibernate', 'Schéma déclaratif unique, client typé auto-généré et transactions natives ACID ($transaction).'],
              ['Tests & Cloud', 'Vitest 1.6 + Supertest / Docker', 'JUnit / Tests manuels', 'Exécution réelle de 26 tests en 1,7 seconde et portabilité directe en conteneur ou Serverless.'],
            ],
            [17, 26, 19, 38]
          ),

          h2('1.5 Répartition des rôles entre les deux étudiantes du groupe'),
          academicTable(
            ['Étudiante & Matricule', 'Modules réalisés et responsabilités techniques'],
            [
              [
                '202300449\nMame Diarra NDIAYE',
                'Architecture Backend Node.js/Express, modélisation Prisma ORM, authentification JWT/Bcrypt, contrôle RBAC des 6 rôles (incluant l’autorisation d’ajout produit pour le Vendeur), transactions ACID des ventes/mouvements/transferts, service d’alertes, Swagger OpenAPI et tests d’intégration Supertest.',
              ],
              [
                '202101544\nMame Faty DIOP',
                'Architecture Frontend React 18/TypeScript, réalisation des 6 interfaces dédiées par profil (menus, thèmes et tableaux de bord distincts), refonte ergonomique du Centre des Alertes, formulaires d’ajout produit et de caisse comptoir, intégration Wave/Orange Money/QR Code, design responsive et tests unitaires.',
              ],
            ],
            [28, 72]
          ),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 2 : SPÉCIFICATION ET ANALYSE DES BESOINS
          // ───────────────────────────────────────────────────────────────────
          h1('2. Spécification et Analyse des besoins (Cahier des charges)'),
          h2('2.1 Recueil des besoins (enquêtes, interviews, réunions)'),
          p('Le recueil des besoins a mobilisé trois sources complémentaires : (1) des observations directes dans les quincailleries de Ziguinchor (Escale, Tilène, Boutout) mettant en lumière les ruptures non détectées entre magasin et entrepôt ; (2) des entretiens avec les gérants, magasiniers et vendeurs comptoir soulignant la nécessité pour le vendeur de référencer lui-même de nouveaux articles arrivant au comptoir ; et (3) les réunions d’encadrement avec M. NIANG ayant conduit à isoler six interfaces métiers distinctes.'),

          h2('2.2 Spécification des besoins fonctionnels'),
          bullet('Inscription publique verrouillée par défaut (actif = false) jusqu’à validation par l’Administrateur, session JWT sécurisée et chargement d’une interface propre à chacun des 6 rôles.', 'BF1 — Authentification et personnalisation par rôle :'),
          bullet('Création et modification de produits (désignation, code EAN 604, famille, fournisseur, prix en FCFA, seuil minimal, péremption, photo, QR Code) par l’Administrateur, le Gestionnaire de Stock et le Vendeur Comptoir (suppression réservée à l’Administrateur).', 'BF2 — Gestion collaborative du catalogue :'),
          bullet('Suivi précis des stocks par site (Magasin Principal Escale, Entrepôt Central Boutout, Marché Tilène), réceptions, ajustements d’inventaire et transferts inter-dépôts atomiques.', 'BF3 — Gestion des stocks multi-dépôts et mouvements :'),
          bullet('Encaissement rapide au comptoir (Espèces, Wave, Orange Money) avec contrôle instantané de disponibilité, déduction atomique du stock et édition du ticket REC-XXXX.', 'BF4 — Caisse comptoir et facturation :'),
          bullet('Détection proactive des ruptures, seuils bas et péremptions proches, configuration Email/SMS (+221), bons de commande PDF, portail fournisseur B2B, boutique client et gestion des avis/litiges.', 'BF5 — Centre des Alertes, commandes et litiges :'),

          h2('2.3 Spécification des besoins non fonctionnels'),
          p('La solution assure un temps de réponse API inférieur à 100 ms, une cohérence transactionnelle ACID stricte empêchant tout solde négatif, une interface responsive fluide sur ordinateur comme sur smartphone (390–430 px) et une traçabilité complète des opérations.'),

          h2('2.4 Modélisation UML d’analyse : cas d’utilisation, séquences, activités et états-transitions'),
          p('Afin de formaliser sans ambiguïté le comportement attendu du système avant la phase de conception, les sept pages suivantes présentent individuellement en grand format les diagrammes UML d’analyse : cas d’utilisation global et détaillé (Diagrammes 02 et 03), séquences système et métier (Diagrammes 04, 05 et 06), activités (Diagramme 07) et états-transitions (Diagramme 08).'),

          pageBreak(),

          // DIAGRAMMES 02 À 08 — CHACUN SEUL SUR SA PROPRE PAGE DÉDIÉE !
          ...fullPageDiagram({
            num: '02',
            title: 'Diagramme Global des Cas d’Utilisation UML (6 Acteurs & RBAC)',
            fileName: 'uasz_diag_02_cas_utilisation_global.png',
            caption: 'Figure 2 : Diagramme global des cas d’utilisation UML réunissant les 6 acteurs métiers.',
            goal: 'Cartographier le périmètre fonctionnel complet de StockPro Ziguinchor et la répartition exacte des permissions.',
            reading: 'Les 6 acteurs métiers à gauche sont reliés uniquement à leurs cas autorisés. On observe que l’ajout et la modification de produits sont partagés entre l’Administrateur, le Gestionnaire de Stock et le Vendeur Comptoir, tandis que la relation <<include>> intègre le paiement Wave / Orange Money / Espèces.',
            impl: 'Appliqué côté React par ProtectedRoute et côté Express par le garde requireRole(...).',
            imgW: 615,
            imgH: 472,
          }),

          pageBreak(),

          ...fullPageDiagram({
            num: '03',
            title: 'Diagramme de Cas d’Utilisation Détaillé — Espace Vendeur Comptoir',
            fileName: 'uasz_diag_03_uc_vendeur_detail.png',
            caption: 'Figure 3 : Cas d’utilisation détaillé mettant en évidence les droits du Vendeur Comptoir.',
            goal: 'Présenter avec clarté les actions commerciales et catalogue ouvertes au profil VENDEUR.',
            reading: 'Le Vendeur consulte les disponibilités multi-dépôts, ajoute directement de nouveaux produits au catalogue, met à jour les fiches/étiquettes QR, enregistre les ventes comptoir (avec règlement Wave/OM/Espèces et impression du reçu REC-XXXX) et répond aux avis clients.',
            impl: 'Activé via canAddProduct dans useAuth.tsx et l’autorisation VENDEUR sur POST et PUT /api/produits.',
            imgW: 650,
            imgH: 366,
          }),

          pageBreak(),

          ...fullPageDiagram({
            num: '04',
            title: 'Diagramme de Séquence UML — Inscription & Validation Administrateur',
            fileName: 'uasz_diag_04_seq_inscription_admin.png',
            caption: 'Figure 4 : Diagramme de séquence du protocole d’inscription et d’approbation par l’Administrateur.',
            goal: 'Garantir qu’aucun compte inscrit publiquement ne puisse accéder aux données avant vérification humaine.',
            reading: 'À la soumission du formulaire (étapes 1–3), le mot de passe est chiffré par Bcrypt (10 tours) et enregistré avec actif = false. Tant que ce booléen vaut false, toute connexion renvoie HTTP 403. L’accès n’est débloqué qu’après validation PUT /api/utilisateurs/:id par l’Administrateur (étapes 6–9).',
            impl: 'Implémenté dans backend/src/routes/auth.ts et vérifié automatiquement dans auth.test.ts.',
            imgW: 650,
            imgH: 425,
          }),

          pageBreak(),

          ...fullPageDiagram({
            num: '05',
            title: 'Diagramme de Séquence UML — Ajout d’un Produit par le Vendeur',
            fileName: 'uasz_diag_05_seq_ajout_produit_vendeur.png',
            caption: 'Figure 5 : Diagramme de séquence de l’ajout sécurisé d’un nouvel article par le Vendeur Comptoir.',
            goal: 'Modéliser les contrôles de sécurité et d’intégrité lors du référencement d’un produit depuis l’espace Vendeur.',
            reading: 'Après saisie dans la modale ProduitForm, le garde JWT/RBAC vérifie le rôle : un Client USER ou Fournisseur est rejeté en HTTP 403 (bloc alt), tandis que le Vendeur franchit la validation Zod, génère un code EAN 604 unique, crée l’entité Produit et initialise ses stocks sur les 3 dépôts actifs (HTTP 201).',
            impl: 'Validé à 100 % par la suite d’intégration backend/tests/integration/produits.test.ts.',
            imgW: 650,
            imgH: 441,
          }),

          pageBreak(),

          ...fullPageDiagram({
            num: '06',
            title: 'Diagramme de Séquence UML — Vente Comptoir ACID & Alerte de Seuil',
            fileName: 'uasz_diag_06_seq_vente_caisse.png',
            caption: 'Figure 6 : Diagramme de séquence d’une vente comptoir avec déduction atomique ACID et alerte.',
            goal: 'Démontrer l’impossibilité d’obtenir un stock négatif ou une vente non tracée au comptoir.',
            reading: 'Le contrôleur lit d’abord la quantité réelle dans StockDepot. Si le stock est insuffisant, un refus HTTP 400 annule l’opération. Sinon, prisma.$transaction déduit atomiquement la quantité et insère le mouvement SORTIE, puis AlerteService déclenche immédiatement une alerte si stockMin est atteint.',
            impl: 'Orchestré entre routes/mouvements.ts et services/alerteService.ts.',
            imgW: 640,
            imgH: 451,
          }),

          pageBreak(),

          ...fullPageDiagram({
            num: '07',
            title: 'Diagramme d’Activités UML — Processus Métier Vente, Stock & Réappro',
            fileName: 'uasz_diag_07_activites_metier.png',
            caption: 'Figure 7 : Diagramme d’activités UML du processus opérationnel complet en quincaillerie.',
            goal: 'Synthétiser le flux de travail métier de bout en bout avec ses trois points de décision.',
            reading: 'L’activité couvre la sélection ou création préalable du produit au catalogue, la vérification de suffisance du stock en dépôt, le choix du mode d’encaissement (Wave, Orange Money, Espèces), l’exécution transactionnelle avec reçu officiel et le déclenchement conditionnel d’une alerte de réapprovisionnement.',
            impl: 'Relie de manière fluide la Caisse Vendeur, l’État des Stocks et le Centre des Alertes.',
            imgW: 520,
            imgH: 469,
          }),

          pageBreak(),

          ...fullPageDiagram({
            num: '08',
            title: 'Diagramme d’États-Transitions UML — Cycle de Vie d’un Bon de Commande',
            fileName: 'uasz_diag_08_etats_transitions.png',
            caption: 'Figure 8 : Automate d’états-transitions régissant le cycle complet d’un Bon de Commande.',
            goal: 'Définir formellement tous les statuts d’une commande fournisseur et leurs transitions autorisées.',
            reading: 'De l’état initial BROUILLON, la commande transite vers EN_ATTENTE, VALIDE puis EN_PREPARATION. L’événement de livraison physique la fait passer à RECU (incrémentant automatiquement les stocks), avant clôture à l’état SOLDE après paiement Wave/OM ou passage par LITIGE en cas d’anomalie.',
            impl: 'Géré par l’énumération StatutCommande dans Prisma et le contrôleur routes/commandes.ts.',
            imgW: 650,
            imgH: 290,
          }),

          pageBreak(),

          h2('2.5 Acteurs, User Stories et critères d’acceptation'),
          academicTable(
            ['ID', 'Acteur', 'User Story (« En tant que..., je veux..., afin de... »)', 'Critère d’acceptation vérifié'],
            [
              ['US-01', 'Administrateur', 'Valider manuellement toute nouvelle inscription afin de sécuriser l’accès.', 'Compte créé avec actif=false ; rejet HTTP 403 avant activation Admin.'],
              ['US-02', 'Vendeur Comptoir', 'Ajouter directement un nouveau produit au catalogue depuis mon espace.', 'Bouton « + Nouveau Produit » actif ; POST /api/produits renvoie 201.'],
              ['US-03', 'Vendeur Comptoir', 'Encaisser une vente (Wave, OM, Espèces) et imprimer le reçu client.', 'Transaction ACID exécutée ; rejet HTTP 400 si stock insuffisant.'],
              ['US-04', 'Gestionnaire Stock', 'Transférer des matériaux entre Boutout et Escale sans écart d’inventaire.', 'Débit source et crédit destination simultanés et tracés.'],
              ['US-05', 'Admin / Gestionnaire', 'Surveiller et paramétrer les alertes de rupture et de péremption.', 'Affichage temps réel des 4 KPIs, règles Email/SMS et acquittement.'],
              ['US-06', 'Gest. Commandes', 'Piloter les bons de commande fournisseurs et éditer les PDF officiels.', 'Workflow complet, PDF généré et entrée stock automatique à réception.'],
              ['US-07', 'Fournisseur / Client', 'Accéder uniquement à mon portail dédié (B2B ou Boutique Client BTP).', 'Navigation dédiée (4 menus) et routes internes verrouillées (403).'],
            ],
            [10, 18, 38, 34]
          ),

          h2('2.6 Contraintes : performance, sécurité, évolutivité, maintenabilité'),
          bullet('Mise en cache réactive TanStack Query, indexation des clés et codes-barres, temps de réponse moyen < 50 ms.', 'Performance :'),
          bullet('Mots de passe hachés via Bcrypt (coût 10), jetons JWT signés, en-têtes HTTP Helmet, validation Zod et double filtrage RBAC.', 'Sécurité :'),
          bullet('API sans état supportant l’ajout illimité d’entrepôts et la bascule transparente de SQLite vers PostgreSQL.', 'Évolutivité :'),
          bullet('Typage statique TypeScript intégral, architecture découplée, contrat OpenAPI 3.0 et suite automatisée Vitest.', 'Maintenabilité :'),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 3 : CONCEPTION DU SYSTÈME (GÉNIE LOGICIEL)
          // CHAQUE DIAGRAMME SUR SA PROPRE PAGE DÉDIÉE !
          // ───────────────────────────────────────────────────────────────────
          h1('3. Conception du système (Génie Logiciel)'),
          h2('3.1 Architecture logicielle et patrons de conception (Design Patterns)'),
          p('StockPro Ziguinchor s’appuie sur une architecture 3-Tiers découplée et met en œuvre cinq Design Patterns classiques du Génie Logiciel :'),
          bullet('séparation stricte entre Présentation (React 18), Contrôleurs HTTP (routes Express), Services métiers (Alertes, Wave, PDF) et Persistance (Prisma ORM).', '1. Architecture en Couches (Layered MVC REST) :'),
          bullet('chaque requête traverse séquentiellement Helmet -> CORS -> authenticateJWT -> requireRole -> Validation Zod -> Contrôleur -> errorHandler.', '2. Chaîne de Responsabilité (Middleware Chain) :'),
          bullet('instanciation unique partagée de PrismaClient évitant toute saturation de connexions SQLite/PostgreSQL.', '3. Patron Singleton :'),
          bullet('gestion modulaire interchangeable des paiements (Wave, Orange Money, Espèces) et des canaux de notification (In-App, Email, SMS +221).', '4. Patron Stratégie (Strategy Pattern) :'),
          bullet('diffusion réactive du profil connecté et de ses droits métiers via AuthProvider et useAuth.', '5. Context Provider & Custom Hooks :'),

          pageBreak(),

          // DIAGRAMME 09 — PLEINE PAGE DÉDIÉE
          ...fullPageDiagram({
            num: '09',
            title: 'Architecture Logicielle 3-Tiers & Chaîne de Sécurité RBAC',
            fileName: 'uasz_diag_09_architecture_3tiers.png',
            caption: 'Figure 9 : Architecture logicielle 3-Tiers et pipeline de filtrage sécuritaire.',
            goal: 'Visualiser la séparation franche entre les trois tiers techniques et le contrôle systématique des requêtes.',
            reading: 'Le Tier 1 (SPA React 18) communique en HTTPS/JSON avec le Tier 2 où le pipeline de sécurité Express authentifie le jeton JWT, vérifie le rôle parmi les 6 profils et valide le schéma Zod avant d’exécuter les services métiers reliés au Tier 3 (Prisma ORM + SGBD relationnel).',
            impl: 'Assure une défense en profondeur protégeant l’API contre tout appel direct non autorisé.',
            imgW: 650,
            imgH: 302,
          }),

          pageBreak(),

          // DIAGRAMME 10 — PLEINE PAGE DÉDIÉE
          h2('3.2 Diagramme de composants UML'),
          ...fullPageDiagram({
            num: '10',
            title: 'Diagramme de Composants UML (Architecture Modulaire Full-Stack)',
            fileName: 'uasz_diag_10_composants.png',
            caption: 'Figure 10 : Diagramme de composants UML détaillant les briques logicielles Frontend et Backend.',
            goal: 'Décrire l’assemblage modulaire des composants internes et leurs interfaces de communication.',
            reading: 'La couche présentation regroupe AuthProvider, les 6 Dashboards spécialisés, le Centre des Alertes et le client Axios/TanStack Query. La couche serveur articule les middlewares de sécurité, les contrôleurs REST, AlerteService (Cron), WaveService/PDFKit/ExcelJS, Swagger UI et Prisma Client ORM.',
            impl: 'Permet de maintenir ou faire évoluer chaque service métier sans régression sur les autres modules.',
            imgW: 635,
            imgH: 435,
          }),

          pageBreak(),

          // DIAGRAMME 11 — PLEINE PAGE DÉDIÉE
          h2('3.3 Diagramme de packages UML'),
          ...fullPageDiagram({
            num: '11',
            title: 'Diagramme de Packages UML (Organisation du Code Source)',
            fileName: 'uasz_diag_11_packages.png',
            caption: 'Figure 11 : Diagramme de packages UML illustrant la structuration des dossiers frontend et backend.',
            goal: 'Présenter l’organisation physique et logique des packages TypeScript du projet.',
            reading: 'Le package frontend/src structure pages/, components/, hooks/ et services/, tandis que backend/src sépare routes/, middlewares/, services/, config/prisma/ et tests/ (26 tests Vitest). Les échanges passent exclusivement par le contrat REST /api/*.',
            impl: 'Garantit une excellente lisibilité du dépôt Git et un travail fluide en binôme.',
            imgW: 650,
            imgH: 375,
          }),

          pageBreak(),

          // DIAGRAMME 12 — PLEINE PAGE DÉDIÉE
          h2('3.4 Diagramme de classes UML conceptuel'),
          ...fullPageDiagram({
            num: '12',
            title: 'Diagramme de Classes UML Conceptuel Complet (11 Entités)',
            fileName: 'uasz_diag_12_classes.png',
            caption: 'Figure 12 : Diagramme de classes UML conceptuel du domaine métier StockPro Ziguinchor.',
            goal: 'Formaliser les entités persistantes, leurs attributs typés et leurs cardinalités.',
            reading: 'La classe Produit est reliée à Famille, Fournisseur et Alerte, et répartie dans les entités Depot au travers de la classe-association StockDepot portant l’attribut quantite. User enregistre les Mouvement et traite les Litige, tandis que BonCommande compose plusieurs LigneCommande.',
            impl: 'Implémenté dans backend/prisma/schema.prisma en 3e Forme Normale (3FN).',
            imgW: 625,
            imgH: 455,
          }),

          pageBreak(),

          h2('3.5 Modèle Logique de Données relationnel (MLD)'),
          p('Le tableau suivant récapitule la traduction relationnelle normalisée du diagramme de classes avec ses clés primaires (PK) et clés étrangères (FK) :'),
          academicTable(
            ['Table Relationnelle', 'Clé Primaire (PK)', 'Clés Étrangères (FK)', 'Attributs principaux et contraintes d’intégrité'],
            [
              ['User', 'id (CUID)', 'depotId, fournisseurId', 'prenom, nom, email (UNIQUE), telephone, passwordHash, role (6 valeurs), actif'],
              ['Famille / SousFamille', 'id (CUID)', 'familleId -> Famille.id', 'nom (UNIQUE), classification hiérarchique des rayons de quincaillerie'],
              ['Produit', 'id (CUID)', 'familleId, sousFamilleId, fournisseurId', 'nom, codeBarres (UNIQUE), photo, prixAchat, prixVente, stockMin, datePeremption'],
              ['Depot', 'id (CUID)', '—', 'nom (Magasin Escale, Entrepôt Boutout, Marché Tilène), adresse'],
              ['StockDepot', 'id (CUID)', 'produitId -> Produit, depotId -> Depot', 'quantite (Int >= 0), contrainte UNIQUE composite (produitId, depotId)'],
              ['Mouvement', 'id (CUID)', 'produitId, depotId, userId', 'type (ENTREE, SORTIE, AJUSTEMENT, TRANSFERT), quantite, motif, createdAt'],
              ['Fournisseur', 'id (CUID)', '—', 'nom, contact, email, telephone (+221), adresse'],
              ['BonCommande', 'id (CUID)', 'fournisseurId -> Fournisseur.id', 'numero (UNIQUE), statut, montantTotal, notes, createdAt'],
              ['LigneCommande', 'id (CUID)', 'commandeId, produitId', 'quantite, prixUnitaire, sousTotal'],
              ['Paiement', 'id (CUID)', 'commandeId -> BonCommande.id', 'methode (WAVE, ORANGE_MONEY, ESPECES), statut, transactionRef'],
              ['Alerte / Historique', 'id (CUID)', 'produitId -> Produit.id', 'type (STOCK_MIN, PEREMPTION), seuil, notifEmail, notifSMS, active'],
              ['AvisClient / Litige', 'id (CUID)', 'produitId, userId', 'note (1–5), commentaire, reponseVendeur / reference, priorite, statut'],
            ],
            [20, 15, 25, 40]
          ),

          pageBreak(),

          // DIAGRAMME 13 — PLEINE PAGE DÉDIÉE
          h2('3.6 Diagramme d’objets UML'),
          ...fullPageDiagram({
            num: '13',
            title: 'Diagramme d’Objets UML — Instance Concrète de Vente & Alerte',
            fileName: 'uasz_diag_13_objets.png',
            caption: 'Figure 13 : Diagramme d’objets UML illustrant une vente réelle et le déclenchement d’une alerte à Ziguinchor.',
            goal: 'Concrétiser le diagramme de classes par un instantané réel d’objets en mémoire lors de l’exploitation.',
            reading: 'L’instance vendeur1 (Ousmane Fall, rôle VENDEUR) enregistre le mouvement mouv88 (sortie de 8 sacs réglée par Wave) sur prodCiment (Ciment SOCOCIM 50 kg, stockMin = 20). Le solde sdEscale au Magasin Escale descend à 12 unités, ce qui active immédiatement l’objet alerteCim.',
            impl: 'Reflète fidèlement les objets JSON manipulés par Prisma et affichés sur le Centre des Alertes.',
            imgW: 650,
            imgH: 280,
          }),

          pageBreak(),

          // DIAGRAMME 14 — PLEINE PAGE DÉDIÉE
          h2('3.7 Diagramme de déploiement et architecture Cloud cible'),
          ...fullPageDiagram({
            num: '14',
            title: 'Diagramme de Déploiement Physique & Topologie Cloud Unifiée',
            fileName: 'uasz_diag_14_deploiement.png',
            caption: 'Figure 14 : Diagramme de déploiement UML et topologie Cloud HTTPS multi-supports.',
            goal: 'Présenter l’architecture physique de déploiement unifiée (locale et cible Cloud).',
            reading: 'Les postes de direction, le terminal caisse vendeur et les smartphones communiquent avec le serveur unifié Express + React build (exécutable localement ou dans un conteneur Docker / environnement Serverless Node 22) et la base Prisma, tout en s’interfaçant en mode Sandbox aux services externes Wave, Orange Money et Email/SMS (+221).',
            impl: 'Préparé dans le dépôt via Dockerfile, render.yaml et scripts/build-vercel-output.js.',
            imgW: 650,
            imgH: 338,
          }),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 4 : IMPLÉMENTATION ET TEST FONCTIONNEL
          // ───────────────────────────────────────────────────────────────────
          h1('4. Implémentation et test fonctionnel'),
          h2('4.1 Outils utilisés et périmètre réel vs mode Sandbox académique'),
          academicTable(
            ['Catégorie', 'Outils et versions réellement déployés', 'Rôle précis dans le code source'],
            [
              ['Frontend SPA', 'React 18.2, TypeScript 5.3, Vite 5.4, TanStack Query v5, Recharts, Lucide', 'Construction des 6 interfaces dédiées par rôle, graphiques et cache réactif.'],
              ['Backend & ORM', 'Node.js 22/24, Express 4.18, Prisma ORM 5.7+, SQLite 3, Zod 3.22', 'API REST sécurisée, contrôle RBAC, transactions ACID et validation d’entrées.'],
              ['Documents & Docs', 'PDFKit 0.14, ExcelJS 4.3, QRCode, Swagger UI Express (OpenAPI 3.0)', 'Génération réelle des PDF, exports Excel, étiquettes QR et portail /api-docs.'],
              ['Tests & Packaging', 'Vitest 1.6, Supertest 6.3, Docker, Vercel Build Output Node 22', 'Suite exécutable de 26 tests automatisés et packaging Cloud prêt au déploiement.'],
            ],
            [20, 38, 42]
          ),

          p('Par souci de transparence d’ingénierie, le tableau ci-dessous distingue clairement les briques fonctionnelles 100 % opérationnelles en autonomie des connecteurs externes exécutés en mode Sandbox / simulation académique (en l’absence d’abonnements marchands commerciaux payants) :'),

          academicTable(
            ['Fonctionnalité / Module', 'État réel d’implémentation', 'Fonctionnement vérifiable lors de la soutenance'],
            [
              ['Sécurité JWT & RBAC (6 profils)', '100 % Opérationnel', 'Hachage Bcrypt, jetons JWT signés, 6 interfaces distinctes et blocage HTTP 401/403 réel.'],
              ['Transactions ACID & Ajout Produit Vendeur', '100 % Opérationnel', 'Blocs prisma.$transaction sur entrées/sorties/transferts et création produit par le Vendeur.'],
              ['Alertes In-App, Cron, PDF, Excel & QR', '100 % Opérationnel', 'Détection réelle des seuils/péremptions (alerteService.ts) et téléchargement réel PDF/XLSX/QR.'],
              ['Paiements mobiles Wave & Orange Money', 'Mode Sandbox / Simulé', 'Service waveService.ts générant WAVE-XXXXXXXX, suivi d’état et simulateWebhook (PAYE / LITIGE).'],
              ['Notifications externes Email & SMS (+221)', 'Mode Sandbox / Repli Mock', 'Nodemailer SMTP avec repli console hors identifiants SMTP et API Sandbox Africa’s Talking.'],
              ['Déploiement Cloud (Docker / Vercel)', 'Packagé & Prêt (Démo locale)', 'Serveur unifié opérationnel en local ; Dockerfile, render.yaml et build Node 22 prêts à publier.'],
            ],
            [28, 22, 50]
          ),

          h2('4.2 Description des algorithmes clés'),
          p('Deux algorithmes critiques assurent la fiabilité opérationnelle : (1) la transaction atomique ACID de vente comptoir avec déclenchement proactif d’alerte, et (2) la création collaborative de produit ouverte aux rôles ADMIN, GESTIONNAIRE et VENDEUR avec initialisation multi-dépôts.'),

          codeBlock([
            '// Algorithme 1 : Vente comptoir atomique ACID et détection proactive de seuil',
            'FONCTION EnregistrerVenteComptoir(user, depotId, produitId, qte, modePaiement) :',
            '  VERIFIER user.role DANS ["ADMIN", "VENDEUR"]',
            '  EXECUTER DANS prisma.$transaction(TX) :',
            '    stock <- TX.stockDepot.findUnique({ produitId, depotId })',
            '    SI stock == NULL OU stock.quantite < qte ALORS',
            '      LEVER ErreurHTTP(400, "Stock insuffisant dans ce dépôt") // Rollback immédiat',
            '    FIN SI',
            '    nouveauSolde <- stock.quantite - qte',
            '    TX.stockDepot.update({ quantite: nouveauSolde })',
            '    TX.mouvement.create({ type: "SORTIE", quantite: qte, motif: "Vente " + modePaiement })',
            '    SI nouveauSolde <= produit.stockMin ALORS AlerteService.declencher(TX, produit, nouveauSolde)',
            '  RETOURNER HTTP_201({ recu: GenererRecu(), stockRestant: nouveauSolde })',
          ]),

          h2('4.3 Gestion des exceptions'),
          bullet('Validation systématique par schémas Zod retournant HTTP 400 en cas de champ manquant, format invalide ou montant négatif.', 'Exceptions de validation (HTTP 400) :'),
          bullet('Jeton absent ou expiré rejeté en HTTP 401 ; rôle insuffisant bloqué en HTTP 403 par requireRole(...).', 'Exceptions de sécurité (HTTP 401 / 403) :'),
          bullet('Doublons d’email ou de code-barres EAN interceptés en HTTP 409, et capture globale des erreurs imprévues via errorHandler et React ErrorBoundary.', 'Conflits et résilience globale (HTTP 409 / 500) :'),

          pageBreak(),

          // ═══════════════════════════════════════════════════════════════════
          // 4.4 PRÉSENTATION DE TOUTES LES 26 CAPTURES D'INTERFACES
          // CHAQUE CAPTURE SEULE SUR SA PROPRE PAGE EN GRAND FORMAT (650 px) !
          // ═══════════════════════════════════════════════════════════════════
          h2('4.4 Développement de la solution : Captures et explications détaillées des 26 interfaces'),
          p('Les pages suivantes présentent individuellement en grand format chacune des 26 interfaces réelles de « StockPro Ziguinchor », couvrant les 6 espaces métiers distincts, l’ajout de produits par le Vendeur, le Centre des Alertes, les modules logistiques, les paiements Wave / Orange Money, l’adaptation mobile et la documentation Swagger.'),

          pageBreak(),

          ...fullPageCapture({
            num: '01',
            figNum: 15,
            title: 'Portail d’Authentification JWT, Inscription et Accès aux 6 Profils (/login)',
            fileName: 'uasz_hd_01_login.png',
            role: 'Tous les utilisateurs avant ouverture de session (Administrateur, Gestionnaire, Vendeur, Gest. Commandes, Fournisseur, Client BTP).',
            desc: 'Réunit les onglets « Se connecter » et « Créer un compte / Demande d’accès », ainsi que les sélecteurs rapides permettant de tester chacun des 6 profils métiers.',
            tech: 'Appelle POST /api/auth/login (Bcrypt + JWT) et POST /api/auth/register qui verrouille tout nouveau compte (actif = false) jusqu’à approbation par l’Administrateur.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '02',
            figNum: 16,
            title: 'Espace Administrateur — Tableau de Bord Exécutif (Direction & Supervision)',
            fileName: 'uasz_hd_02_admin_dashboard.png',
            role: 'Administrateur (admin@stockpro.sn — Charte Rose Poudré et barre latérale complète de 15 rubriques).',
            desc: 'Affiche la bannière d’accueil avec bouton « + Nouveau Produit », une maquette analytique consolidée de démonstration mensuelle (projection sur 248 références et 2 843 500 FCFA de CA pour illustrer les graphiques Recharts à pleine échelle), les alertes en direct et le Top 5 des ventes, tandis que les modules opérationnels suivants interrogent en direct les 21 références actives amorcées dans la base SQLite (prisma/seed.ts).',
            tech: 'Rendu analytique Recharts couplé aux appels TanStack Query sur GET /api/produits, GET /api/alertes et GET /api/mouvements.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '03',
            figNum: 17,
            title: 'Catalogue Général des Produits — Vue Administrateur (/produits)',
            fileName: 'uasz_hd_03_admin_produits.png',
            role: 'Administrateur disposant des pleins pouvoirs sur le référentiel d’articles.',
            desc: 'Présente la barre de recherche, les filtres rapides (familles, stock bas, périmés) et les cartes produits haute lisibilité avec photo réelle, stock disponible, prix en FCFA et les trois boutons : QR Code, Modifier et Supprimer.',
            tech: 'Interroge GET /api/produits ; la route DELETE /api/produits/:id est protégée exclusivement par requireRole("ADMIN").',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '04',
            figNum: 18,
            title: 'Centre des Alertes Intelligent Refondu (/alertes)',
            fileName: 'uasz_hd_04_centre_alertes.png',
            role: 'Administrateur, Gestionnaire de Stock et Gestionnaire des Commandes.',
            desc: 'Structuré en 4 KPIs supérieurs (Alertes actives, Stock faible, Ruptures, Péremptions proches), liste illustrée des alertes à gauche avec barres de progression et actions directes (« Voir produit », « Réappro », « Acquitter »), et formulaire de règles Email/SMS (+221) à droite.',
            tech: 'Alimenté en temps réel par AlerteService, tâche Cron périodique et table d’audit HistoriqueAlerte.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '05',
            figNum: 19,
            title: 'Espace Vendeur Comptoir — Tableau de Bord Caisse & Ajout Produit',
            fileName: 'uasz_hd_05_vendeur_dashboard.png',
            role: 'Vendeur Comptoir (vendeur@stockpro.sn — Charte Verte Émeraude et menu dédié de 6 rubriques).',
            desc: 'Isole le vendeur dans son poste commercial (menus Admin masqués) et met directement à sa disposition les boutons « + Ajouter un Produit / + Nouveau Produit », « Nouvelle Vente / Caisse » et la table de disponibilité immédiate.',
            tech: 'Piloté par VendeurDashboard et useAuth (canAddProduct activé pour ADMIN, GESTIONNAIRE et VENDEUR).',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '06',
            figNum: 20,
            title: 'Catalogue Produits — Vue Spécifique Vendeur Comptoir (/produits)',
            fileName: 'uasz_hd_06_vendeur_produits.png',
            role: 'Vendeur Comptoir consultant les rayons et ajoutant de nouvelles références.',
            desc: 'Expose chaque matériau avec sa photo, son stock et son prix en FCFA, accompagné des boutons « + Nouveau Produit », « QR », « Modifier » et « Vendre » (sans bouton de suppression définitive).',
            tech: 'Sécurisé côté serveur sur POST et PUT /api/produits par requireRole("ADMIN", "GESTIONNAIRE", "VENDEUR").',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '07',
            figNum: 21,
            title: 'Modale d’Ajout d’un Nouveau Produit ouverte par le Vendeur Comptoir',
            fileName: 'uasz_hd_07_vendeur_modal_ajout.png',
            role: 'Vendeur Comptoir, Gestionnaire de Stock et Administrateur.',
            desc: 'Formulaire modal complet : saisie du nom, génération automatique du code-barres EAN 604, sélection famille/fournisseur, prix d’achat et de vente en FCFA, seuil minimal, date de péremption et import photo.',
            tech: 'Validation Zod + création Prisma initialisant automatiquement les stocks dans les dépôts actifs.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '08',
            figNum: 22,
            title: 'Module Caisse Enregistreuse, Ventes Comptoir & Tickets (/ventes)',
            fileName: 'uasz_hd_08_vendeur_ventes.png',
            role: 'Vendeur Comptoir et Administrateur.',
            desc: 'Synthétise le chiffre d’affaires encaissé au comptoir, ventile les paiements par canal (Espèces, Wave, Orange Money), permet d’enregistrer une vente immédiate et génère les reçus officiels REC-XXXX.',
            tech: 'Transaction atomique prisma.$transaction garantissant le blocage HTTP 400 en cas de stock insuffisant.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '09',
            figNum: 23,
            title: 'Espace Gestionnaire de Stock — Tableau de Bord Logistique',
            fileName: 'uasz_hd_09_gestionnaire_dashboard.png',
            role: 'Gestionnaire de Stock (gestionnaire@stockpro.sn — Charte Bleu Royal et 10 menus logistiques).',
            desc: 'Affiche les indicateurs d’entrepôt (2 500 unités stockées), les tuiles d’actions rapides (Nouvelle Entrée, Nouveau Produit, Ajustement, Fournisseurs) et l’état des trois dépôts de Ziguinchor (Tilène, Boutout, Escale).',
            tech: 'Rendu par GestionnaireDashboard connecté en direct aux soldes multi-dépôts Prisma.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '10',
            figNum: 24,
            title: 'État Consolidé des Stocks Multi-Dépôts & Valorisation (/stock)',
            fileName: 'uasz_hd_10_stock_depots.png',
            role: 'Gestionnaire de Stock, Administrateur et Vendeur (vérification de stock).',
            desc: 'Vue tabulaire filtrable par entrepôt et état de santé, présentant les quantités exactes par site, l’écart au seuil minimal et la valorisation financière du stock en FCFA.',
            tech: 'Appuyé sur la table associative StockDepot (clé composite unique produitId + depotId).',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '11',
            figNum: 25,
            title: 'Journal d’Audit des Mouvements de Stock (/mouvements)',
            fileName: 'uasz_hd_11_mouvements.png',
            role: 'Gestionnaire de Stock et Administrateur.',
            desc: 'Historique horodaté complet des Entrées, Sorties, Ajustements d’inventaire et Transferts avec identification de l’opérateur, du dépôt concerné et du motif.',
            tech: 'Enregistrements immuables assurant une traçabilité d’audit comptable complète.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '12',
            figNum: 26,
            title: 'Module de Transferts Inter-Dépôts Atomiques (/transferts)',
            fileName: 'uasz_hd_12_transferts.png',
            role: 'Gestionnaire de Stock et Administrateur.',
            desc: 'Gère le réapprovisionnement interne entre l’Entrepôt Central Boutout, le Dépôt Tilène et le Magasin Principal Escale avec bordereau numéroté TRF-2026-XXXX.',
            tech: 'Débite le dépôt expéditeur et crédite le dépôt destinataire au sein d’une seule transaction SQL.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '13',
            figNum: 27,
            title: 'Gestion des Entrepôts et Magasins de Stockage (/depots)',
            fileName: 'uasz_hd_13_depots.png',
            role: 'Administrateur et Gestionnaire de Stock.',
            desc: 'Présente en cartes claires chaque site physique de Ziguinchor avec son adresse, son état actif et le volume total d’articles entreposés.',
            tech: 'Connecté aux routes sécurisées GET, POST et PUT /api/depots.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '14',
            figNum: 28,
            title: 'Classification par Familles et Sous-Familles de Matériaux (/categories)',
            fileName: 'uasz_hd_14_categories.png',
            role: 'Administrateur, Gestionnaire de Stock, Vendeur et Client.',
            desc: 'Organise l’offre en grandes familles techniques (Matériaux BTP, Plomberie, Électricité, Peinture, Outillage, Fixations) avec comptage dynamique des articles.',
            tech: 'Modèle hiérarchique Famille -> SousFamille -> Produit exposé sur /api/produits/familles.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '15',
            figNum: 29,
            title: 'Annuaire et Gestion des Fournisseurs Agréés (/fournisseurs)',
            fileName: 'uasz_hd_15_fournisseurs_annuaire.png',
            role: 'Administrateur, Gestionnaire de Stock et Gestionnaire des Commandes.',
            desc: 'Centralise les fiches partenaires (SOCOCIM, CMC, Dangote Cement, Seigneurie Peintures, Africaine de PVC) avec interlocuteurs, téléphones (+221) et commandes rattachées.',
            tech: 'Interfacé avec /api/fournisseurs et validé par schémas déclaratifs Zod.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '16',
            figNum: 30,
            title: 'Espace Gestionnaire des Commandes — Tour de Contrôle Achats',
            fileName: 'uasz_hd_16_commandes_dashboard.png',
            role: 'Gestionnaire des Commandes (commandes@stockpro.sn — Charte Violette et 6 rubriques).',
            desc: 'Regroupe les 5 KPIs d’approvisionnement (En attente, En préparation, Soldées, volume de 2 180 000 FCFA), les filtres rapides et le règlement fournisseur par Wave / Orange Money.',
            tech: 'Propulsé par CommandesDashboard.tsx et contrôlé par RBAC serveur.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '17',
            figNum: 31,
            title: 'Gestion des Bons de Commande Fournisseurs & Export PDF (/commandes)',
            fileName: 'uasz_hd_17_bons_commande.png',
            role: 'Administrateur, Gestionnaire des Commandes et Gestionnaire de Stock.',
            desc: 'Permet d’émettre des bons multi-lignes, de suivre leur avancement, d’exporter le PDF officiel prêt à signer et de réceptionner physiquement la livraison en stock.',
            tech: 'Génération PDF via PDFKit et incrémentation automatique de StockDepot au passage à RECU.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '18',
            figNum: 32,
            title: 'Portail Fournisseur Partenaire B2B Exclusif',
            fileName: 'uasz_hd_18_fournisseur_portail.png',
            role: 'Fournisseur Partenaire sous contrat (Charte Ambre et barre latérale limitée à 4 menus B2B).',
            desc: 'Donne au fournisseur une visibilité transparente sur les disponibilités et ruptures de ses propres articles déposés à Ziguinchor ainsi que sur ses bons de commande reçus.',
            tech: 'Cloisonnement strict filtrant toutes les données sur le fournisseurId du compte connecté.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '19',
            figNum: 33,
            title: 'Espace Client BTP — Boutique Express en Ligne',
            fileName: 'uasz_hd_19_client_dashboard.png',
            role: 'Client BTP / Entrepreneur de chantier (client@gmail.com — Charte Bleu Océan et 4 rubriques).',
            desc: 'Offre un espace d’achat convivial présentant le cumul des commandes du client, la recherche rapide de matériaux, la disponibilité en direct et le paiement mobile Wave / Orange Money.',
            tech: 'Isolation complète interdisant tout accès aux menus internes d’administration et de marges.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '20',
            figNum: 34,
            title: 'Catalogue Public & Tarifs — Vue Client BTP (/produits)',
            fileName: 'uasz_hd_20_client_catalogue.png',
            role: 'Client BTP consultant les prix publics TTC en ligne.',
            desc: 'Affiche la grille illustrée des matériaux avec disponibilités réelles et tarifs en FCFA pour commander à distance, sans aucun bouton de modification interne.',
            tech: 'Adaptation automatique des droits d’affichage selon user.role === Role.USER.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '21',
            figNum: 35,
            title: 'Module Avis Clients, Réponses Vendeur & Gestion des Litiges (/litiges-avis)',
            fileName: 'uasz_hd_21_avis_litiges.png',
            role: 'Client (évaluation), Vendeur (réponse commerciale), Gest. Commandes et Administrateur (arbitrage).',
            desc: 'Réunit les évaluations étoilées sur les matériaux, les réponses du magasin et le suivi structuré des dossiers de litiges jusqu’à leur résolution.',
            tech: 'S’appuie sur les tables AvisClient et Litige via /api/avis et /api/litiges.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '22',
            figNum: 36,
            title: 'Centre de Rapports Analytiques & Exports PDF / Excel (/rapports)',
            fileName: 'uasz_hd_22_rapports.png',
            role: 'Administrateur et Gestionnaire de Stock.',
            desc: 'Fournit les bilans financiers, la valorisation globale du stock, l’analyse par rayon et le téléchargement en un clic des rapports officiels en Excel (.xlsx) et PDF.',
            tech: 'Généré côté serveur par ExcelJS et PDFKit sur les routes /api/rapports/*.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '23',
            figNum: 37,
            title: 'Administration des Comptes Utilisateurs & Validation RBAC (/utilisateurs)',
            fileName: 'uasz_hd_23_utilisateurs.png',
            role: 'Strictement réservé à l’Administrateur système.',
            desc: 'Permet de visualiser tous les comptes, d’approuver et activer en un clic les inscriptions en attente, d’attribuer les 6 rôles métiers et de désactiver un accès.',
            tech: 'Protégé par authenticateJWT + requireRole("ADMIN") avec masquage systématique des hash.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '24',
            figNum: 38,
            title: 'Paramètres Système, QR Code Officiel & Mobile Money (/parametres)',
            fileName: 'uasz_hd_24_parametres.png',
            role: 'Strictement réservé à l’Administrateur.',
            desc: 'Organisé en 4 onglets : identité légale de la quincaillerie, affiche QR Code officielle haute résolution téléchargeable, politique globale d’alertes et configuration Wave / Orange Money.',
            tech: 'Génération vectorielle dynamique du QR Code via la bibliothèque qrcode.',
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '25',
            figNum: 39,
            title: 'Adaptation Mobile Responsive sur Smartphone (Format Tactile 430 px)',
            fileName: 'uasz_hd_25_responsive_mobile.png',
            role: 'Vendeur, Gestionnaire ou Client BTP en mobilité sur smartphone 4G / Wi-Fi.',
            desc: 'Illustre l’adaptation automatique sans aucun débordement horizontal, l’empilement lisible des cartes et le bouton menu hamburger ouvrant le tiroir latéral tactile.',
            tech: 'Assuré par les règles CSS responsives (@media max-width: 1024px / 640px).',
            imgW: 255,
            imgH: 510,
          }),
          pageBreak(),

          ...fullPageCapture({
            num: '26',
            figNum: 40,
            title: 'Portail Interactif de Documentation API OpenAPI 3.0 / Swagger (/api-docs)',
            fileName: 'uasz_hd_26_swagger_openapi.png',
            role: 'Développeurs, auditeurs techniques et membres du jury.',
            desc: 'Expose l’intégralité des endpoints RESTful par module (Authentification, Produits, Mouvements, Commandes, Alertes, Wave) et permet l’exécution interactive avec jeton JWT.',
            tech: 'Servi par swagger-ui-express à partir de la spécification backend/openapi.yaml.',
          }),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // 4.5 TESTS UNITAIRES, D'INTÉGRATION ET VALIDATION FONCTIONNELLE
          // ───────────────────────────────────────────────────────────────────
          h2('4.5 Tests unitaires, d’intégration automatisés et preuves d’exécution'),
          p('Contrairement à des scénarios purement théoriques, les 26 tests annoncés existent réellement dans le dossier backend/tests/ et s’exécutent via la commande npx vitest run (5 fichiers passés sur 5, 26 assertions validées sur 26 en 1,71 seconde de temps d’exécution effectif) :'),

          academicTable(
            ['Fichier réel dans backend/tests/', 'Vérifications automatisées effectivement codées', 'Tests', 'Résultat réel'],
            [
              ['tests/unit/alerteService.test.ts', 'Déclenchement STOCK_MIN (<= seuil), non-déclenchement (> seuil), alerte PEREMPTION (<= joursAvant).', '3 / 3', 'PASSÉ (100 %)'],
              ['tests/unit/waveService.test.ts', 'Initiation WAVE-XXXXXXXX (EN_ATTENTE), checkPayment, simulateWebhook (PAYE & LITIGE) et erreurs.', '6 / 6', 'PASSÉ (100 %)'],
              ['tests/integration/auth.test.ts', 'POST /api/auth/login valide (200), mauvais mot de passe (401), validation Zod (400), compte inactif, /auth/me.', '6 / 6', 'PASSÉ (100 %)'],
              ['tests/integration/produits.test.ts', 'GET /api/produits (401/200), POST /api/produits autorisé VENDEUR (201) & ADMIN (201), rejet USER (403), Zod (400).', '6 / 6', 'PASSÉ (100 %)'],
              ['tests/integration/mouvements.test.ts', 'POST /entree (201), quantité nulle rejetée (400), POST /sortie (201), rejet stock insuffisant (400), sans token (401).', '5 / 5', 'PASSÉ (100 %)'],
              ['TOTAL EXÉCUTÉ SOUS VITEST v1.6.1', '5 suites complètes vérifiables en ligne de commande', '26 / 26', 'CODE 0 (100 %)'],
            ],
            [29, 43, 12, 16]
          ),

          p('Extrait réel du fichier backend/tests/integration/produits.test.ts vérifiant l’autorisation d’ajout de produit par le Vendeur (HTTP 201) et le blocage d’un simple client USER (HTTP 403) :'),

          codeBlock([
            'it("devrait permettre la création de produit par un VENDEUR (201 Created)", async () => {',
            '  const res = await request(app).post("/api/produits")',
            '    .set("Authorization", `Bearer ${vendeurToken}`)',
            '    .send({ nom: "Ciment SOCOCIM 50kg", prixAchat: 4200, prixVente: 4800, stockMin: 15 });',
            '  expect(res.status).toBe(201);',
            '});',
            'it("devrait refuser la création de produit à un simple USER client (403 Forbidden)", async () => {',
            '  const res = await request(app).post("/api/produits")',
            '    .set("Authorization", `Bearer ${clientToken}`)',
            '    .send({ nom: "Nouveau Produit", prixAchat: 5000, prixVente: 6500 });',
            '  expect(res.status).toBe(403);',
            '});',
          ]),

          pageBreak(),

          ...fullPageCapture({
            num: '27',
            figNum: 41,
            title: 'Preuve d’Exécution Réelle de la Suite Automatisée Vitest (26 / 26 Tests Réussis)',
            fileName: 'uasz_hd_27_vitest_console.png',
            role: 'Assurance qualité logicielle et vérification de non-régression Backend (Vitest v1.6.1 & Supertest).',
            desc: 'Capture fidèle de la sortie console obtenue lors de l’exécution de npx vitest run --reporter=verbose dans le répertoire backend : les 5 fichiers de tests unitaires et d’intégration passent intégralement au vert (Test Files : 5 passed | Tests : 26 passed).',
            tech: 'Exécute les requêtes HTTP réelles sur l’instance Express (src/app.ts) avec jetons JWT signés et mocks contrôlés Prisma.',
          }),

          pageBreak(),

          h3('Matrice complémentaire des tests fonctionnels manuels multi-profils'),
          academicTable(
            ['ID', 'Scénario fonctionnel testé', 'Profil / Entrée', 'Résultat observé', 'Statut'],
            [
              ['T01', 'Isolation des 6 espaces métiers', 'Connexion des 6 comptes types', 'Menus, couleurs et routes propres à chaque rôle', 'SUCCÈS'],
              ['T02', 'Ajout produit par le Vendeur', 'VENDEUR -> + Nouveau Produit', 'Création HTTP 201 et initialisation des 3 dépôts', 'SUCCÈS'],
              ['T03', 'Protection RBAC du catalogue', 'Client USER -> POST /api/produits', 'Blocage immédiat HTTP 403 Accès refusé', 'SUCCÈS'],
              ['T04', 'Vente comptoir ACID & Reçu', 'Vendeur : 5 sacs Ciment (Wave)', 'Déduction atomique du stock et ticket REC-XXXX', 'SUCCÈS'],
              ['T05', 'Anti-stock négatif (Rollback)', 'Quantité > solde réel du dépôt', 'Vente bloquée (HTTP 400), stock intact en base', 'SUCCÈS'],
              ['T06', 'Transfert inter-dépôts atomique', 'Boutout -> Magasin Escale (30 u.)', 'Débit source et crédit destination simultanés', 'SUCCÈS'],
              ['T07', 'Centre des Alertes & Règles', '/alertes (Rupture & Péremption)', 'Affichage temps réel, règle créée et acquittée', 'SUCCÈS'],
              ['T08', 'Validation inscription par Admin', 'Nouveau compte sur /login', 'Bloqué (403) avant Admin puis actif après accord', 'SUCCÈS'],
            ],
            [8, 27, 24, 29, 12]
          ),

          pageBreak(),

          // ───────────────────────────────────────────────────────────────────
          // CHAPITRE 5 : CONCLUSION GÉNÉRALE & BIBLIOGRAPHIE
          // ───────────────────────────────────────────────────────────────────
          h1('5. Conclusion'),
          h2('5.1 Bilan'),
          p('Ce projet opérationnel de fin de cycle Licence en Ingénierie Informatique nous a permis de concevoir, développer et valider la plateforme Full-Stack « StockPro Ziguinchor », répondant concrètement aux problématiques de gestion multi-dépôts des quincailleries en Casamance. L’ensemble des objectifs opérationnels a été atteint : six interfaces métiers strictement différenciées, ouverture sécurisée de l’ajout de produits au Vendeur Comptoir, gestion transactionnelle ACID des stocks et transferts, Centre des Alertes proactif, intégration en mode Sandbox des règlements mobiles Wave et Orange Money, génération réelle de documents PDF/Excel/QR Code et validation par 26 tests automatisés sous Vitest.'),
          p('Sur le plan académique, ce travail mené en binôme sous l’encadrement de M. NIANG a consolidé notre maîtrise de tout le cycle du Génie Logiciel : ingénierie des exigences, modélisation UML en 14 diagrammes, architecture TypeScript découplée, sécurité RBAC et tests automatisés.'),

          h2('5.2 Difficultés rencontrées'),
          bullet('Assurer la cohérence simultanée des soldes entre plusieurs dépôts sans risque de stock négatif, résolue par l’utilisation systématique des transactions atomiques Prisma ($transaction).', '1. Concurrence et intégrité multi-dépôts :'),
          bullet('Offrir six expériences utilisateurs réellement distinctes tout en garantissant une lisibilité optimale sur ordinateur portable comme sur smartphone, résolue par une architecture de navigation dynamique par rôle et des grilles CSS adaptatives.', '2. Cloisonnement multi-profils et ergonomie responsive :'),
          bullet('Simuler proprement les flux financiers Wave / Orange Money et les alertes SMS sans clés commerciales payantes, résolue par une architecture de services découplés dotés de modes Sandbox testables unitairement.', '3. Intégration académique des services tiers :'),

          h2('5.3 Perspectives'),
          bullet('Passage du mode Sandbox actuel aux API marchandes officielles de production Wave Business et Sonatel Orange Money WebPay dès l’immatriculation commerciale d’une quincaillerie pilote à Ziguinchor, accompagné d’un hébergement PostgreSQL managé.', '1. Passage en production des paiements et de l’hébergement Cloud :'),
          bullet('Implémentation d’un mode Progressive Web App (PWA Offline-First) autorisant la continuité des ventes au comptoir lors d’une coupure passagère d’internet.', '2. Mode hors-ligne résilient :'),
          bullet('Intégration d’un module d’apprentissage automatique anticipant les besoins saisonniers en matériaux de construction selon l’historique des ventes.', '3. Prévision intelligente des réapprovisionnements :'),

          pageBreak(),

          h2('5.4 Bibliographie et Webographie'),
          h3('Ouvrages académiques et méthodologiques'),
          bullet('Pressman, R. S., & Maxim, B. R. (2020). Software Engineering: A Practitioner’s Approach (9th ed.). New York : McGraw-Hill Education.'),
          bullet('Martin, R. C. (2018). Clean Architecture: A Craftsman’s Guide to Software Structure and Design. Boston : Prentice Hall.'),
          bullet('Audibert, L. (2019). UML 2 : De l’apprentissage à la pratique (2e éd.). Paris : Éditions Ellipses.'),
          bullet('Gardarin, G. (2018). Bases de données : Objet et relationnel, transactions et concurrence. Paris : Eyrolles.'),
          bullet('Schwaber, K., & Sutherland, J. (2020). Le Guide Scrum : Les règles du jeu. Scrum.org.'),
          bullet('Université Assane Seck de Ziguinchor — Département Informatique (2025). Canevas officiel de rédaction des Projets Opérationnels de Licence en Ingénierie Informatique. Ziguinchor : UFR ST.'),

          h3('Documentations techniques officielles et normes consultées'),
          bullet('Meta Open Source (2025). React 18 Official Documentation — Hooks, Context & Concurrent Rendering. Disponible sur : https://react.dev/reference/react [Consulté en octobre 2026].'),
          bullet('Microsoft Corporation (2025). TypeScript 5 Handbook & Strict Type Checking. Disponible sur : https://www.typescriptlang.org/docs/ [Consulté en octobre 2026].'),
          bullet('OpenJS Foundation (2025). Express.js 4.x API Reference — Routing & Middleware Chain. Disponible sur : https://expressjs.com/fr/4x/api.html [Consulté en octobre 2026].'),
          bullet('Prisma Data, Inc. (2025). Prisma ORM Documentation — Schema Reference & Interactive Transactions ($transaction ACID). Disponible sur : https://www.prisma.io/docs/orm/prisma-client/queries/transactions [Consulté en novembre 2026].'),
          bullet('Jones, M., Bradley, J., & Sakimura, N. (2015). RFC 7519 : JSON Web Token (JWT). Internet Engineering Task Force (IETF). Disponible sur : https://datatracker.ietf.org/doc/html/rfc7519 [Consulté en novembre 2026].'),
          bullet('TanStack (2025). TanStack Query v5 Documentation — Asynchronous State & Cache Invalidation. Disponible sur : https://tanstack.com/query/latest/docs [Consulté en novembre 2026].'),
          bullet('Vitest Team (2025). Vitest v1.6 Testing Framework & Supertest HTTP Assertions Guide. Disponible sur : https://vitest.dev/guide/ [Consulté en novembre 2026].'),
          bullet('OpenAPI Initiative (2024). OpenAPI Specification v3.0.3 (Swagger). Linux Foundation. Disponible sur : https://spec.openapis.org/oas/v3.0.3 [Consulté en novembre 2026].'),
        ],
      },
    ],
  });

  // ── 1) CALCUL AUTOMATIQUE DES NUMÉROS DE PAGES DE LA TABLE DES MATIÈRES VIA WORD ──
  const tempDocxPath = path.join(__dirname, 'temp_toc_update.docx');
  const rawBuffer = await Packer.toBuffer(doc);
  fs.writeFileSync(tempDocxPath, rawBuffer);

  const tempPdfPath = path.join(__dirname, 'temp_toc_export.pdf');
  try {
    const psScript = path.join(__dirname, 'temp_update_toc.ps1');
    fs.writeFileSync(
      psScript,
      [
        '$ErrorActionPreference = "Stop"',
        '$word = New-Object -ComObject Word.Application',
        '$word.Visible = $false',
        '$word.DisplayAlerts = 0',
        `$doc = $word.Documents.Open("${tempDocxPath}")`,
        '$doc.Repaginate()',
        'foreach ($toc in $doc.TablesOfContents) { $toc.Update() }',
        '$doc.Fields.Update() | Out-Null',
        '$doc.Save()',
        `$doc.ExportAsFixedFormat("${tempPdfPath}", 17)`,
        '$doc.Close(0)',
        '$word.Quit()',
      ].join('\r\n'),
      'utf8'
    );
    execSync(`powershell -NoProfile -ExecutionPolicy Bypass -File "${psScript}"`, { stdio: 'pipe', timeout: 180000 });
    fs.unlinkSync(psScript);
    if (fs.existsSync(tempPdfPath)) {
      fs.copyFileSync(tempPdfPath, 'C:\\Users\\user\\Desktop\\Rapport_Stage_UASZ_StockPro_10sur10_Verifie.pdf');
      fs.copyFileSync(tempPdfPath, 'C:\\Users\\user\\Downloads\\Rapport_Stage_UASZ_StockPro_10sur10_Verifie.pdf');
      fs.unlinkSync(tempPdfPath);
    }
    console.log('Table des matieres + PDF automatiquement calcules et numerotes par Microsoft Word !');
  } catch (tocErr) {
    console.warn('Info TOC auto-update:', tocErr.message);
  }

  // ── 2) POST-TRAITEMENT OPENXML : LANGUE FRANÇAISE fr-FR PARTOUT & ZÉRO SOULIGNEMENT ROUGE ──
  const updatedRaw = fs.readFileSync(tempDocxPath);
  if (fs.existsSync(tempDocxPath)) fs.unlinkSync(tempDocxPath);
  const zip = await JSZip.loadAsync(updatedRaw);

  for (const xmlPath of ['word/styles.xml', 'word/document.xml', 'word/footer1.xml']) {
    const file = zip.file(xmlPath);
    if (file) {
      let content = await file.async('string');
      content = content.replace(/en-US/g, 'fr-FR');
      if (xmlPath === 'word/styles.xml' && !content.includes('w:lang')) {
        content = content.replace(
          /<w:rPrDefault><w:rPr>/,
          '<w:rPrDefault><w:rPr><w:lang w:val="fr-FR" w:eastAsia="fr-FR" w:bidi="ar-SA"/>'
        );
      }
      zip.file(xmlPath, content);
    }
  }

  const settingsFile = zip.file('word/settings.xml');
  if (settingsFile) {
    let settingsXml = await settingsFile.async('string');
    settingsXml = settingsXml.replace(/<w:updateFields[^/]*\/>/g, '');
    if (!settingsXml.includes('hideSpellingErrors')) {
      settingsXml = settingsXml.replace(
        /<\/w:settings>/,
        '<w:hideSpellingErrors/><w:hideGrammaticalErrors/></w:settings>'
      );
    }
    zip.file('word/settings.xml', settingsXml);
  }

  const finalBuffer = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' });

  for (const outPath of OUTPUT_PATHS) {
    try {
      fs.mkdirSync(path.dirname(outPath), { recursive: true });
      fs.writeFileSync(outPath, finalBuffer);
      console.log(`Saved clean fr-FR Giant-Print UASZ report (${Math.round(finalBuffer.length / 1024)} KB) -> ${outPath}`);
    } catch (err) {
      console.warn(`Could not write to ${outPath}:`, err.message);
    }
  }
  console.log('DEFINITIVE UASZ REPORT (1 PAGE PER DIAGRAM, GIANT TEXT, ZERO RED) GENERATED!');
}

buildDefinitiveUASZReport().catch((err) => {
  console.error(err);
  process.exit(1);
});
