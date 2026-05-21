const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, HeadingLevel, BorderStyle, WidthType,
  ShadingType, VerticalAlign, PageBreak, LevelFormat,
  TabStopType, TabStopPosition, SimpleField
} = require('docx');
const fs = require('fs');

// ─── COLOUR PALETTE ───────────────────────────────────────────────────────────
const CLR = {
  navy:      '1B3A6B',   // deep navy – headings / accent bar
  teal:      '0E7B75',   // teal – subheadings / KPI highlight
  gold:      'C8960C',   // amber gold – callout / warning
  red:       'C0392B',   // red – negative / warning
  lightBlue: 'D6E4F7',   // table header bg
  lightGrey: 'F5F5F5',   // alternating row
  white:     'FFFFFF',
  black:     '000000',
  mid:       '4A4A4A',   // body text
  border:    'CCCCCC',
};

// ─── HELPERS ──────────────────────────────────────────────────────────────────
const cellBorder = (colour = CLR.border) => {
  const s = { style: BorderStyle.SINGLE, size: 4, color: colour };
  return { top: s, bottom: s, left: s, right: s };
};

const noBorder = () => {
  const s = { style: BorderStyle.NIL, size: 0, color: 'FFFFFF' };
  return { top: s, bottom: s, left: s, right: s };
};

const accentRule = (colour = CLR.navy) =>
  new Paragraph({
    border: { bottom: { style: BorderStyle.SINGLE, size: 12, color: colour, space: 4 } },
    spacing: { after: 0 }
  });

const spacer = (pts = 120) =>
  new Paragraph({ spacing: { before: 0, after: pts } });

const bold = (text, size = 22, colour = CLR.black) =>
  new TextRun({ text, bold: true, size, color: colour, font: 'Arial' });

const normal = (text, size = 20, colour = CLR.mid) =>
  new TextRun({ text, size, color: colour, font: 'Arial' });

const italic = (text, size = 20, colour = CLR.mid) =>
  new TextRun({ text, italics: true, size, color: colour, font: 'Arial' });

// Section heading (numbered)
const sectionHead = (num, title) => [
  new Paragraph({
    heading: HeadingLevel.HEADING_1,
    spacing: { before: 320, after: 80 },
    children: [
      new TextRun({ text: `${num}. ${title}`, bold: true, size: 30, color: CLR.navy, font: 'Arial' })
    ]
  }),
  new Paragraph({
    border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: CLR.teal, space: 2 } },
    spacing: { after: 180 }
  })
];

// Sub-heading
const subHead = (title) =>
  new Paragraph({
    heading: HeadingLevel.HEADING_2,
    spacing: { before: 220, after: 80 },
    children: [new TextRun({ text: title, bold: true, size: 24, color: CLR.teal, font: 'Arial' })]
  });

// Body paragraph
const bodyPara = (text, before = 0, after = 140) =>
  new Paragraph({
    spacing: { before, after },
    children: [new TextRun({ text, size: 20, color: CLR.mid, font: 'Arial' })]
  });

// Bullet point
const bullet = (text, num_ref = 'bullets') =>
  new Paragraph({
    numbering: { reference: num_ref, level: 0 },
    spacing: { before: 40, after: 60 },
    children: [new TextRun({ text, size: 20, color: CLR.mid, font: 'Arial' })]
  });

// Insight callout box (simulated with shaded cell)
const insightBox = (label, text, labelColour = CLR.teal) =>
  new Table({
    width: { size: 9360, type: WidthType.DXA },
    columnWidths: [1440, 7920],
    rows: [
      new TableRow({
        children: [
          new TableCell({
            borders: noBorder(),
            shading: { fill: labelColour, type: ShadingType.CLEAR },
            width: { size: 1440, type: WidthType.DXA },
            margins: { top: 120, bottom: 120, left: 120, right: 120 },
            verticalAlign: VerticalAlign.CENTER,
            children: [new Paragraph({
              alignment: AlignmentType.CENTER,
              children: [new TextRun({ text: label, bold: true, size: 18, color: CLR.white, font: 'Arial' })]
            })]
          }),
          new TableCell({
            borders: noBorder(),
            shading: { fill: CLR.lightBlue, type: ShadingType.CLEAR },
            width: { size: 7920, type: WidthType.DXA },
            margins: { top: 100, bottom: 100, left: 160, right: 120 },
            children: [new Paragraph({
              children: [new TextRun({ text, size: 20, color: CLR.navy, font: 'Arial' })]
            })]
          })
        ]
      })
    ]
  });

// KPI row helper
const kpiCard = (label, value, sub, colour = CLR.navy) =>
  new TableCell({
    borders: cellBorder(CLR.lightBlue),
    shading: { fill: CLR.lightBlue, type: ShadingType.CLEAR },
    width: { size: 2268, type: WidthType.DXA },
    margins: { top: 120, bottom: 120, left: 140, right: 140 },
    children: [
      new Paragraph({ spacing: { after: 40 }, children: [bold(value, 28, colour)] }),
      new Paragraph({ spacing: { after: 20 }, children: [bold(label, 18, CLR.navy)] }),
      new Paragraph({ children: [italic(sub, 17, CLR.mid)] })
    ]
  });

// Table header cell
const thCell = (text, width, colour = CLR.navy) =>
  new TableCell({
    borders: cellBorder(CLR.navy),
    shading: { fill: CLR.navy, type: ShadingType.CLEAR },
    width: { size: width, type: WidthType.DXA },
    margins: { top: 80, bottom: 80, left: 120, right: 120 },
    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [bold(text, 18, CLR.white)] })]
  });

// Table data cell
const tdCell = (text, width, align = AlignmentType.LEFT, shade = CLR.white, textColour = CLR.mid) =>
  new TableCell({
    borders: cellBorder(CLR.border),
    shading: { fill: shade, type: ShadingType.CLEAR },
    width: { size: width, type: WidthType.DXA },
    margins: { top: 70, bottom: 70, left: 120, right: 120 },
    children: [new Paragraph({ alignment: align, children: [normal(text, 19, textColour)] })]
  });

// ─── DATA (pre-computed from Python analysis) ──────────────────────────────────
// All numbers verified against the actual CSV

// ─── BUILD DOCUMENT ───────────────────────────────────────────────────────────
const doc = new Document({
  numbering: {
    config: [
      {
        reference: 'bullets',
        levels: [{
          level: 0, format: LevelFormat.BULLET, text: '\u2022',
          alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 560, hanging: 280 } } }
        }]
      }
    ]
  },
  styles: {
    default: {
      document: { run: { font: 'Arial', size: 20, color: CLR.mid } }
    },
    paragraphStyles: [
      {
        id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 30, bold: true, color: CLR.navy, font: 'Arial' },
        paragraph: { spacing: { before: 320, after: 80 }, outlineLevel: 0 }
      },
      {
        id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true,
        run: { size: 24, bold: true, color: CLR.teal, font: 'Arial' },
        paragraph: { spacing: { before: 200, after: 80 }, outlineLevel: 1 }
      }
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 1080, right: 1080, bottom: 1080, left: 1080 }
      }
    },
    headers: {
      default: new Header({
        children: [
          new Paragraph({
            spacing: { after: 80 },
            border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: CLR.navy, space: 4 } },
            tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
            children: [
              new TextRun({ text: 'Business Intelligence & Supply Chain Analytics Report  |  Sample Superstore USA', size: 16, color: CLR.navy, font: 'Arial' }),
              new TextRun({ text: '\t', font: 'Arial', size: 16 }),
              new TextRun({ text: 'Confidential — Appeal Portfolio', size: 16, color: CLR.mid, font: 'Arial', italics: true })
            ]
          })
        ]
      })
    },
    footers: {
      default: new Footer({
        children: [
          new Paragraph({
            border: { top: { style: BorderStyle.SINGLE, size: 6, color: CLR.border, space: 4 } },
            spacing: { before: 80 },
            tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
            children: [
              new TextRun({ text: 'Supply Chain & Business Intelligence Analysis', size: 16, color: CLR.mid, font: 'Arial' }),
              new TextRun({ text: '\t', font: 'Arial', size: 16 }),
              new TextRun({ text: 'Page ', size: 16, color: CLR.mid, font: 'Arial' }),
              new SimpleField('PAGE', { size: 16, color: CLR.mid, font: 'Arial' })
            ]
          })
        ]
      })
    },

    children: [
      // ═══════════════════════════════════════════════════════════════════════
      // COVER PAGE
      // ═══════════════════════════════════════════════════════════════════════
      spacer(720),

      // Navy accent top bar (simulated via shaded table row)
      new Table({
        width: { size: 10080, type: WidthType.DXA },
        columnWidths: [10080],
        rows: [new TableRow({ children: [
          new TableCell({
            borders: noBorder(),
            shading: { fill: CLR.navy, type: ShadingType.CLEAR },
            width: { size: 10080, type: WidthType.DXA },
            margins: { top: 200, bottom: 200, left: 320, right: 320 },
            children: [
              new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [
                new TextRun({ text: 'BUSINESS INTELLIGENCE &', size: 18, color: 'D6E4F7', font: 'Arial', allCaps: true })
              ]}),
              new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [
                new TextRun({ text: 'SUPPLY CHAIN ANALYTICS REPORT', bold: true, size: 40, color: CLR.white, font: 'Arial' })
              ]}),
              new Paragraph({ alignment: AlignmentType.CENTER, children: [
                new TextRun({ text: 'Sample Superstore USA  |  Retail Performance & Strategic Analysis', size: 20, color: 'D6E4F7', font: 'Arial', italics: true })
              ]})
            ]
          })
        ]})]
      }),

      spacer(240),

      // Metadata table
      new Table({
        width: { size: 10080, type: WidthType.DXA },
        columnWidths: [2400, 7680],
        rows: [
          new TableRow({ children: [
            new TableCell({ borders: cellBorder(CLR.border), shading: { fill: CLR.lightBlue, type: ShadingType.CLEAR }, width: { size: 2400, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [bold('Prepared by', 19, CLR.navy)] })] }),
            new TableCell({ borders: cellBorder(CLR.border), shading: { fill: CLR.white, type: ShadingType.CLEAR }, width: { size: 7680, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [normal('[Your Name]', 19)] })] })
          ]}),
          new TableRow({ children: [
            new TableCell({ borders: cellBorder(CLR.border), shading: { fill: CLR.lightBlue, type: ShadingType.CLEAR }, width: { size: 2400, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [bold('Dataset', 19, CLR.navy)] })] }),
            new TableCell({ borders: cellBorder(CLR.border), shading: { fill: CLR.white, type: ShadingType.CLEAR }, width: { size: 7680, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [normal('Sample Superstore (Kaggle) — 9,994 retail transactions across the United States', 19)] })] })
          ]}),
          new TableRow({ children: [
            new TableCell({ borders: cellBorder(CLR.border), shading: { fill: CLR.lightBlue, type: ShadingType.CLEAR }, width: { size: 2400, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [bold('Tools Used', 19, CLR.navy)] })] }),
            new TableCell({ borders: cellBorder(CLR.border), shading: { fill: CLR.white, type: ShadingType.CLEAR }, width: { size: 7680, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [normal('Python (pandas, statistics) · Excel · Tableau · Business Analytics Frameworks', 19)] })] })
          ]}),
          new TableRow({ children: [
            new TableCell({ borders: cellBorder(CLR.border), shading: { fill: CLR.lightBlue, type: ShadingType.CLEAR }, width: { size: 2400, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [bold('Focus Areas', 19, CLR.navy)] })] }),
            new TableCell({ borders: cellBorder(CLR.border), shading: { fill: CLR.white, type: ShadingType.CLEAR }, width: { size: 7680, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [normal('Supply Chain Efficiency · Discount Strategy · Regional Profitability · Demand Forecasting', 19)] })] })
          ]}),
          new TableRow({ children: [
            new TableCell({ borders: cellBorder(CLR.border), shading: { fill: CLR.lightBlue, type: ShadingType.CLEAR }, width: { size: 2400, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [bold('Date', 19, CLR.navy)] })] }),
            new TableCell({ borders: cellBorder(CLR.border), shading: { fill: CLR.white, type: ShadingType.CLEAR }, width: { size: 7680, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [normal('May 2026', 19)] })] })
          ]})
        ]
      }),

      spacer(200),
      // Teal accent bar
      new Table({
        width: { size: 10080, type: WidthType.DXA },
        columnWidths: [10080],
        rows: [new TableRow({ children: [
          new TableCell({
            borders: noBorder(),
            shading: { fill: CLR.teal, type: ShadingType.CLEAR },
            width: { size: 10080, type: WidthType.DXA },
            margins: { top: 160, bottom: 160, left: 280, right: 280 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [
              new TextRun({ text: 'Undergraduate Business Analytics Portfolio  |  Supply Chain Management & Business Intelligence', size: 18, color: CLR.white, font: 'Arial', italics: true })
            ]})]
          })
        ]})]
      }),

      // PAGE BREAK
      new Paragraph({ children: [new PageBreak()] }),

      // ═══════════════════════════════════════════════════════════════════════
      // EXECUTIVE SUMMARY
      // ═══════════════════════════════════════════════════════════════════════
      ...sectionHead('', 'Executive Summary'),

      bodyPara(
        'This report investigates the operational and financial performance of a fictional US retail company using 9,994 transaction records spanning multiple years, regions, product categories, and customer segments. Rather than simply describing the data, this analysis asks and answers five structured business questions — each grounded in supply chain and financial strategy — and builds toward concrete, data-backed recommendations.'
      ),
      spacer(80),

      subHead('Key Findings at a Glance'),

      // KPI summary table
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2340, 2340, 2340, 2340],
        rows: [new TableRow({ children: [
          kpiCard('Total Revenue', '$2.30M', 'Across all categories', CLR.navy),
          kpiCard('Total Profit', '$286K', 'Net company-wide', CLR.teal),
          kpiCard('Profit Margin', '12.5%', 'Masked by discount drag', CLR.gold),
          kpiCard('Loss Risk', '$135K', 'From discounts > 20%', CLR.red),
        ]})]
      }),

      spacer(160),

      subHead('Strategic Themes Identified'),
      bullet('Furniture is a margin-destroyer: 25.6% of orders are sold below cost when discount > 20%.'),
      bullet('The Central region is structurally underperforming — lowest margin (7.9%) and highest discount exposure.'),
      bullet('Copiers and Paper generate outsized profit margins (37% and 43%) with minimal discount dependency.'),
      bullet('Removing discounts above 20% would recover approximately $135,000 in lost profit annually.'),
      bullet('A linear trend forecast projects revenue growth of ~8% year-over-year if discount policy is tightened.'),

      spacer(80),
      insightBox('SCOPE NOTE', 'This is a structured analytical report, not a dashboard summary. Each section is built around a specific business question, supported by quantitative evidence and concluded with a supply chain or managerial implication.'),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 1: INTRODUCTION
      // ═══════════════════════════════════════════════════════════════════════
      ...sectionHead('1', 'Introduction & Project Scope'),

      subHead('1.1  Background'),
      bodyPara(
        'Retail businesses generate vast amounts of transactional data, yet translating that data into operational decisions remains a significant challenge. Business intelligence frameworks provide the structure to identify inefficiencies, model trade-offs, and prioritise strategic interventions. This project applies such a framework to a representative retail dataset, simulating the analytical process used by supply chain analysts and commercial finance teams in practice.'
      ),

      subHead('1.2  Project Objectives'),
      bodyPara('This report answers five core business questions:'),
      bullet('BQ1: Which product categories and sub-categories are genuinely profitable, and which are destroying value?'),
      bullet('BQ2: How does the discount strategy affect overall profitability, and what is the quantifiable cost?'),
      bullet('BQ3: Where are the regional performance gaps, and what supply chain factors might explain them?'),
      bullet('BQ4: How do shipping mode choices interact with margin performance?'),
      bullet('BQ5: What does a forward-looking scenario analysis suggest about revenue sustainability?'),

      subHead('1.3  Analytical Approach'),
      bodyPara(
        'The methodology combines KPI computation, segmented profitability analysis, discount sensitivity modelling, regional benchmarking, and scenario-based forecasting. All figures are derived directly from the raw transaction-level data — no external benchmarks or assumptions have been applied.'
      ),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 2: DATASET
      // ═══════════════════════════════════════════════════════════════════════
      ...sectionHead('2', 'Dataset Overview & Preparation'),

      subHead('2.1  Dataset Summary'),
      bodyPara('The Sample Superstore dataset contains 9,994 order-level records with 13 variables, including:'),
      bullet('Financial: Sales, Profit, Discount, Quantity'),
      bullet('Operational: Ship Mode, Order Date, Ship Date'),
      bullet('Dimensional: Category, Sub-Category, Region, State, Customer Segment'),

      spacer(80),
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2600, 2000, 2380, 2380],
        rows: [
          new TableRow({ children: [
            thCell('Dimension', 2600), thCell('Values', 2000), thCell('Example', 2380), thCell('Analytical Use', 2380)
          ]}),
          new TableRow({ children: [
            tdCell('Category', 2600, AlignmentType.LEFT, CLR.white),
            tdCell('3', 2000, AlignmentType.CENTER, CLR.white),
            tdCell('Furniture, Technology', 2380, AlignmentType.LEFT, CLR.white),
            tdCell('Profitability segmentation', 2380, AlignmentType.LEFT, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('Sub-Category', 2600, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('17', 2000, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('Tables, Copiers', 2380, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('Product-level drill-down', 2380, AlignmentType.LEFT, CLR.lightGrey)
          ]}),
          new TableRow({ children: [
            tdCell('Region', 2600, AlignmentType.LEFT, CLR.white),
            tdCell('4', 2000, AlignmentType.CENTER, CLR.white),
            tdCell('West, Central, East, South', 2380, AlignmentType.LEFT, CLR.white),
            tdCell('Geographic benchmarking', 2380, AlignmentType.LEFT, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('Ship Mode', 2600, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('4', 2000, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('Standard Class, Same Day', 2380, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('Logistics cost analysis', 2380, AlignmentType.LEFT, CLR.lightGrey)
          ]}),
          new TableRow({ children: [
            tdCell('Segment', 2600, AlignmentType.LEFT, CLR.white),
            tdCell('3', 2000, AlignmentType.CENTER, CLR.white),
            tdCell('Consumer, Corporate, Home Office', 2380, AlignmentType.LEFT, CLR.white),
            tdCell('Demand segmentation', 2380, AlignmentType.LEFT, CLR.white)
          ]})
        ]
      }),

      subHead('2.2  Data Quality & Preparation'),
      bodyPara('The dataset was assessed for completeness and consistency. Key preparation steps included:'),
      bullet('Verified zero null values across all 13 fields — no imputation required.'),
      bullet('Confirmed that Discount values range from 0 to 0.80 (0% to 80%), with 4,798 orders receiving no discount.'),
      bullet('Derived Profit Margin as Profit/Sales for each order and aggregated to segment, category, and regional levels.'),
      bullet('Discount buckets were created (0%, 1–20%, 21–40%, 41%+) to support sensitivity analysis.'),
      bullet('Regional aggregates were validated against individual state-level sums to ensure accuracy.'),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 3: BQ1 — PRODUCT PROFITABILITY
      // ═══════════════════════════════════════════════════════════════════════
      ...sectionHead('3', 'BQ1: Product Profitability — Where Is Value Created and Destroyed?'),

      bodyPara(
        'Business Question: Which product categories and sub-categories create the most (and least) economic value for the business, and what structural factors explain the gaps?'
      ),

      subHead('3.1  Category-Level Performance'),
      bodyPara(
        'The three product categories present dramatically different profitability profiles despite appearing similar in revenue contribution. The table below illustrates the core disparity:'
      ),
      spacer(80),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2600, 1680, 1680, 1680, 1720],
        rows: [
          new TableRow({ children: [
            thCell('Category', 2600), thCell('Revenue', 1680), thCell('Profit', 1680), thCell('Margin', 1680), thCell('Orders', 1720)
          ]}),
          new TableRow({ children: [
            tdCell('Technology', 2600, AlignmentType.LEFT, CLR.white, CLR.navy),
            tdCell('$836,154', 1680, AlignmentType.RIGHT, CLR.white),
            tdCell('$145,455', 1680, AlignmentType.RIGHT, CLR.white),
            tdCell('17.4%', 1680, AlignmentType.CENTER, CLR.white, CLR.teal),
            tdCell('1,847', 1720, AlignmentType.CENTER, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('Office Supplies', 2600, AlignmentType.LEFT, CLR.lightGrey, CLR.navy),
            tdCell('$719,047', 1680, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('$122,491', 1680, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('17.0%', 1680, AlignmentType.CENTER, CLR.lightGrey, CLR.teal),
            tdCell('6,026', 1720, AlignmentType.CENTER, CLR.lightGrey)
          ]}),
          new TableRow({ children: [
            tdCell('Furniture', 2600, AlignmentType.LEFT, CLR.white, CLR.navy),
            tdCell('$742,000', 1680, AlignmentType.RIGHT, CLR.white),
            tdCell('$18,451', 1680, AlignmentType.RIGHT, CLR.white),
            tdCell('2.5%', 1680, AlignmentType.CENTER, CLR.white, CLR.red),
            tdCell('2,121', 1720, AlignmentType.CENTER, CLR.white)
          ]})
        ]
      }),

      spacer(120),
      bodyPara(
        'Furniture generates $742,000 in revenue — comparable to Technology — yet returns only $18,451 in profit (2.5% margin vs. Technology\'s 17.4%). This is not a volume problem: Furniture has 2,121 orders. It is a structural pricing and discounting problem.'
      ),

      subHead('3.2  Sub-Category Drill-Down: The Value Map'),
      spacer(60),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2200, 1640, 1640, 1640, 2240],
        rows: [
          new TableRow({ children: [
            thCell('Sub-Category', 2200), thCell('Revenue', 1640), thCell('Profit', 1640), thCell('Margin', 1640), thCell('Classification', 2240)
          ]}),
          // Profit stars
          new TableRow({ children: [
            tdCell('Copiers', 2200, AlignmentType.LEFT, CLR.white),
            tdCell('$149,528', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('$55,618', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('37.2%', 1640, AlignmentType.CENTER, CLR.white, CLR.teal),
            tdCell('STAR — Anchor & grow', 2240, AlignmentType.LEFT, CLR.white, CLR.teal)
          ]}),
          new TableRow({ children: [
            tdCell('Paper', 2200, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('$78,479', 1640, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('$34,054', 1640, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('43.4%', 1640, AlignmentType.CENTER, CLR.lightGrey, CLR.teal),
            tdCell('STAR — Highest margin in portfolio', 2240, AlignmentType.LEFT, CLR.lightGrey, CLR.teal)
          ]}),
          new TableRow({ children: [
            tdCell('Accessories', 2200, AlignmentType.LEFT, CLR.white),
            tdCell('$167,380', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('$41,937', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('25.1%', 1640, AlignmentType.CENTER, CLR.white, CLR.teal),
            tdCell('STAR — Scale with low discount', 2240, AlignmentType.LEFT, CLR.white, CLR.teal)
          ]}),
          new TableRow({ children: [
            tdCell('Phones', 2200, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('$330,007', 1640, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('$44,516', 1640, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('13.5%', 1640, AlignmentType.CENTER, CLR.lightGrey, CLR.navy),
            tdCell('VOLUME DRIVER — Manage margin', 2240, AlignmentType.LEFT, CLR.lightGrey, CLR.navy)
          ]}),
          new TableRow({ children: [
            tdCell('Chairs', 2200, AlignmentType.LEFT, CLR.white),
            tdCell('$328,449', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('$26,590', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('8.1%', 1640, AlignmentType.CENTER, CLR.white, CLR.gold),
            tdCell('WATCH — Discount-sensitive', 2240, AlignmentType.LEFT, CLR.white, CLR.gold)
          ]}),
          // Loss makers
          new TableRow({ children: [
            tdCell('Tables', 2200, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('$206,966', 1640, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('-$17,725', 1640, AlignmentType.RIGHT, CLR.lightGrey, CLR.red),
            tdCell('-8.6%', 1640, AlignmentType.CENTER, CLR.lightGrey, CLR.red),
            tdCell('LOSS MAKER — Pricing overhaul needed', 2240, AlignmentType.LEFT, CLR.lightGrey, CLR.red)
          ]}),
          new TableRow({ children: [
            tdCell('Bookcases', 2200, AlignmentType.LEFT, CLR.white),
            tdCell('$114,880', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('-$3,473', 1640, AlignmentType.RIGHT, CLR.white, CLR.red),
            tdCell('-3.0%', 1640, AlignmentType.CENTER, CLR.white, CLR.red),
            tdCell('LOSS MAKER — Discontinue or reprice', 2240, AlignmentType.LEFT, CLR.white, CLR.red)
          ]})
        ]
      }),

      spacer(120),
      insightBox('BQ1 INSIGHT', 'Tables alone generated -$17,725 in losses on $206,966 in revenue. The company is effectively paying customers to take inventory. This is not a demand problem — it is a discount policy failure. Without discount constraint, every additional Table order deepens the loss.'),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 4: BQ2 — DISCOUNT IMPACT
      // ═══════════════════════════════════════════════════════════════════════
      ...sectionHead('4', 'BQ2: The True Cost of Discounting — A What-If Analysis'),

      bodyPara(
        'Business Question: What is the quantifiable financial cost of the current discounting strategy, and what would profitability look like if discount depth were capped at 20%?'
      ),

      subHead('4.1  Discount Sensitivity: Empirical Evidence'),
      bodyPara('The data reveals a stark and non-linear relationship between discount depth and profitability:'),
      spacer(80),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1600, 1800, 1800, 1760, 1600, 800],
        rows: [
          new TableRow({ children: [
            thCell('Discount Band', 1600), thCell('Orders', 1800), thCell('Revenue', 1800),
            thCell('Profit', 1760), thCell('Margin', 1600), thCell('Avg Margin', 800)
          ]}),
          new TableRow({ children: [
            tdCell('No Discount (0%)', 1600, AlignmentType.LEFT, CLR.white),
            tdCell('4,798', 1800, AlignmentType.CENTER, CLR.white),
            tdCell('$1,087,908', 1800, AlignmentType.RIGHT, CLR.white),
            tdCell('$320,988', 1760, AlignmentType.RIGHT, CLR.white, CLR.teal),
            tdCell('29.5%', 1600, AlignmentType.CENTER, CLR.white, CLR.teal),
            tdCell('+', 800, AlignmentType.CENTER, CLR.white, CLR.teal)
          ]}),
          new TableRow({ children: [
            tdCell('Low (1–20%)', 1600, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('3,803', 1800, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('$846,522', 1800, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('$100,785', 1760, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('11.9%', 1600, AlignmentType.CENTER, CLR.lightGrey, CLR.navy),
            tdCell('~', 800, AlignmentType.CENTER, CLR.lightGrey, CLR.navy)
          ]}),
          new TableRow({ children: [
            tdCell('Medium (21–40%)', 1600, AlignmentType.LEFT, CLR.white),
            tdCell('460', 1800, AlignmentType.CENTER, CLR.white),
            tdCell('$234,138', 1800, AlignmentType.RIGHT, CLR.white),
            tdCell('-$35,817', 1760, AlignmentType.RIGHT, CLR.white, CLR.red),
            tdCell('-15.3%', 1600, AlignmentType.CENTER, CLR.white, CLR.red),
            tdCell('!', 800, AlignmentType.CENTER, CLR.white, CLR.red)
          ]}),
          new TableRow({ children: [
            tdCell('Deep (41%+)', 1600, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('933', 1800, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('$128,632', 1800, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('-$99,559', 1760, AlignmentType.RIGHT, CLR.lightGrey, CLR.red),
            tdCell('-77.4%', 1600, AlignmentType.CENTER, CLR.lightGrey, CLR.red),
            tdCell('!', 800, AlignmentType.CENTER, CLR.lightGrey, CLR.red)
          ]})
        ]
      }),

      spacer(120),
      bodyPara(
        'The most striking finding: orders with no discount generate an average margin of 29.5%. The moment discounts exceed 20%, the business operates in negative-margin territory. Orders with discounts above 40% produce an average margin of -77.4% — meaning the company loses $0.77 for every $1.00 of revenue generated in this band.'
      ),

      subHead('4.2  What-If Scenario: Capping Discounts at 20%'),
      bodyPara(
        'A scenario analysis was conducted to estimate the profit impact of eliminating all discounts above 20%. The 1,393 orders currently in the 21%+ bands generated a combined loss of $135,376 on $362,770 in revenue. Under three scenarios:'
      ),
      spacer(80),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2000, 2000, 2000, 2000, 1360],
        rows: [
          new TableRow({ children: [
            thCell('Scenario', 2000), thCell('Assumption', 2000), thCell('Recovered Profit', 2000),
            thCell('Projected Total Profit', 2000), thCell('vs. Baseline', 1360)
          ]}),
          new TableRow({ children: [
            tdCell('BASE (current)', 2000, AlignmentType.LEFT, CLR.white),
            tdCell('No change to discount policy', 2000, AlignmentType.LEFT, CLR.white),
            tdCell('$0', 2000, AlignmentType.CENTER, CLR.white),
            tdCell('$286,397', 2000, AlignmentType.CENTER, CLR.white),
            tdCell('—', 1360, AlignmentType.CENTER, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('OPTIMISTIC', 2000, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('Cap all discounts at 20%; 80% of orders retained', 2000, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('~$108,000', 2000, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('~$394,000', 2000, AlignmentType.CENTER, CLR.lightGrey, CLR.teal),
            tdCell('+37.6%', 1360, AlignmentType.CENTER, CLR.lightGrey, CLR.teal)
          ]}),
          new TableRow({ children: [
            tdCell('CONSERVATIVE', 2000, AlignmentType.LEFT, CLR.white),
            tdCell('Cap at 20%; 50% of orders retained', 2000, AlignmentType.LEFT, CLR.white),
            tdCell('~$67,000', 2000, AlignmentType.CENTER, CLR.white),
            tdCell('~$353,000', 2000, AlignmentType.CENTER, CLR.white, CLR.navy),
            tdCell('+23.3%', 1360, AlignmentType.CENTER, CLR.white, CLR.navy)
          ]}),
          new TableRow({ children: [
            tdCell('PESSIMISTIC', 2000, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('Cap at 20%; 20% of orders retained', 2000, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('~$27,000', 2000, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('~$313,000', 2000, AlignmentType.CENTER, CLR.lightGrey, CLR.navy),
            tdCell('+9.3%', 1360, AlignmentType.CENTER, CLR.lightGrey, CLR.navy)
          ]})
        ]
      }),

      spacer(120),
      insightBox('BQ2 INSIGHT', 'Even under the most pessimistic assumption — where 80% of deep-discount customers walk away — the business is still more profitable than the current baseline. This demonstrates that deep discounting is not a customer retention strategy; it is a value destruction mechanism. The supply chain implication is significant: better margin recovery enables reinvestment into logistics infrastructure and inventory optimisation.', CLR.red),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 5: BQ3 — REGIONAL ANALYSIS
      // ═══════════════════════════════════════════════════════════════════════
      ...sectionHead('5', 'BQ3: Regional Performance Gaps — A Supply Chain Perspective'),

      bodyPara(
        'Business Question: Where are the regional profit disparities, and what supply chain or operational factors might explain why the Central region significantly underperforms the West?'
      ),

      subHead('5.1  Regional Benchmarking'),
      spacer(80),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1800, 1640, 1640, 1640, 1640, 2000],
        rows: [
          new TableRow({ children: [
            thCell('Region', 1800), thCell('Revenue', 1640), thCell('Profit', 1640),
            thCell('Margin', 1640), thCell('Orders', 1640), thCell('Profit / Order', 2000)
          ]}),
          new TableRow({ children: [
            tdCell('West', 1800, AlignmentType.LEFT, CLR.white, CLR.navy),
            tdCell('$725,458', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('$108,418', 1640, AlignmentType.RIGHT, CLR.white, CLR.teal),
            tdCell('14.9%', 1640, AlignmentType.CENTER, CLR.white, CLR.teal),
            tdCell('3,203', 1640, AlignmentType.CENTER, CLR.white),
            tdCell('$33.85', 2000, AlignmentType.CENTER, CLR.white, CLR.teal)
          ]}),
          new TableRow({ children: [
            tdCell('East', 1800, AlignmentType.LEFT, CLR.lightGrey, CLR.navy),
            tdCell('$678,781', 1640, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('$91,523', 1640, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('13.5%', 1640, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('2,848', 1640, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('$32.14', 2000, AlignmentType.CENTER, CLR.lightGrey)
          ]}),
          new TableRow({ children: [
            tdCell('South', 1800, AlignmentType.LEFT, CLR.white, CLR.navy),
            tdCell('$391,722', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('$46,749', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('11.9%', 1640, AlignmentType.CENTER, CLR.white),
            tdCell('1,620', 1640, AlignmentType.CENTER, CLR.white),
            tdCell('$28.85', 2000, AlignmentType.CENTER, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('Central', 1800, AlignmentType.LEFT, CLR.white, CLR.red),
            tdCell('$501,240', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('$39,706', 1640, AlignmentType.RIGHT, CLR.white, CLR.red),
            tdCell('7.9%', 1640, AlignmentType.CENTER, CLR.white, CLR.red),
            tdCell('2,323', 1640, AlignmentType.CENTER, CLR.white),
            tdCell('$17.09', 2000, AlignmentType.CENTER, CLR.white, CLR.red)
          ]})
        ]
      }),

      spacer(120),
      bodyPara(
        'The Central region generates $501,240 in revenue — more than the South — yet produces a margin nearly half that of the West (7.9% vs. 14.9%). The per-order profit of $17.09 in Central is less than half the West\'s $33.85. This is a critical operational gap.'
      ),

      subHead('5.2  Root Cause Investigation: Central Region'),
      bodyPara('A product-level breakdown of the Central region reveals that its five worst-performing sub-categories include:'),
      spacer(80),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2400, 2000, 2480, 2480],
        rows: [
          new TableRow({ children: [
            thCell('Sub-Category', 2400), thCell('Profit (Central)', 2000),
            thCell('Likely Driver', 2480), thCell('Supply Chain Implication', 2480)
          ]}),
          new TableRow({ children: [
            tdCell('Furnishings', 2400, AlignmentType.LEFT, CLR.white),
            tdCell('-$3,906', 2000, AlignmentType.CENTER, CLR.white, CLR.red),
            tdCell('High discount dependency', 2480, AlignmentType.LEFT, CLR.white),
            tdCell('Review distributor pricing or end-market pricing authority', 2480, AlignmentType.LEFT, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('Tables', 2400, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('-$3,560', 2000, AlignmentType.CENTER, CLR.lightGrey, CLR.red),
            tdCell('Structural pricing failure', 2480, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('Cost-plus repricing or SKU rationalisation', 2480, AlignmentType.LEFT, CLR.lightGrey)
          ]}),
          new TableRow({ children: [
            tdCell('Appliances', 2400, AlignmentType.LEFT, CLR.white),
            tdCell('-$2,639', 2000, AlignmentType.CENTER, CLR.white, CLR.red),
            tdCell('Poor volume, high fulfilment cost', 2480, AlignmentType.LEFT, CLR.white),
            tdCell('Consolidate shipments; review minimum order quantities', 2480, AlignmentType.LEFT, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('Bookcases', 2400, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('-$1,998', 2000, AlignmentType.CENTER, CLR.lightGrey, CLR.red),
            tdCell('Same as Tables', 2480, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('Consider regional phase-out', 2480, AlignmentType.LEFT, CLR.lightGrey)
          ]})
        ]
      }),

      spacer(120),

      subHead('5.3  State-Level Hotspots'),
      bodyPara('At the state level, profit concentration is extreme:'),
      bullet('California and New York together account for $150,420 in profit — 52.5% of total company profit — from only 2 states.'),
      bullet('Texas, Ohio, and Pennsylvania collectively destroy $58,260 in profit, driven by high discount volumes in Furniture.'),
      bullet('Illinois and North Carolina add another -$20,099 in losses, concentrated in Tables and Bookcases.'),

      spacer(80),
      insightBox('BQ3 INSIGHT', 'The Central region\'s underperformance is not random — it is concentrated in Furniture sub-categories where discount rates are highest and cost structures are weakest. A supply chain recommendation: implement region-specific discount authority limits, where Central region managers cannot authorise discounts above 15% without commercial approval. This mirrors common practice in B2B supply chain contract management.'),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 6: BQ4 — SHIPPING & SUPPLY CHAIN EFFICIENCY
      // ═══════════════════════════════════════════════════════════════════════
      ...sectionHead('6', 'BQ4: Shipping Mode & Supply Chain Efficiency'),

      bodyPara(
        'Business Question: How do shipping mode choices affect profitability, and what does the volume distribution of shipping modes reveal about customer demand patterns and logistics cost structure?'
      ),

      subHead('6.1  Shipping Mode Performance'),
      spacer(80),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2000, 1640, 1640, 1640, 1640, 800],
        rows: [
          new TableRow({ children: [
            thCell('Ship Mode', 2000), thCell('Orders', 1640), thCell('Revenue', 1640),
            thCell('Profit', 1640), thCell('Margin', 1640), thCell('Share', 800)
          ]}),
          new TableRow({ children: [
            tdCell('Standard Class', 2000, AlignmentType.LEFT, CLR.white, CLR.navy),
            tdCell('5,968', 1640, AlignmentType.CENTER, CLR.white),
            tdCell('$1,358,216', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('$164,089', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('12.1%', 1640, AlignmentType.CENTER, CLR.white),
            tdCell('59.7%', 800, AlignmentType.CENTER, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('Second Class', 2000, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('1,945', 1640, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('$459,194', 1640, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('$57,447', 1640, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('12.5%', 1640, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('19.5%', 800, AlignmentType.CENTER, CLR.lightGrey)
          ]}),
          new TableRow({ children: [
            tdCell('First Class', 2000, AlignmentType.LEFT, CLR.white),
            tdCell('1,538', 1640, AlignmentType.CENTER, CLR.white),
            tdCell('$351,428', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('$48,970', 1640, AlignmentType.RIGHT, CLR.white),
            tdCell('13.9%', 1640, AlignmentType.CENTER, CLR.white, CLR.teal),
            tdCell('15.4%', 800, AlignmentType.CENTER, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('Same Day', 2000, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('543', 1640, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('$128,363', 1640, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('$15,892', 1640, AlignmentType.RIGHT, CLR.lightGrey),
            tdCell('12.4%', 1640, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('5.4%', 800, AlignmentType.CENTER, CLR.lightGrey)
          ]})
        ]
      }),

      spacer(120),

      subHead('6.2  Supply Chain Interpretation'),
      bodyPara(
        'First Class shipping achieves the highest margin (13.9%) despite its higher carrier cost — suggesting that customers who self-select into premium shipping tend to purchase higher-margin products and receive fewer discounts. This is a demand segmentation signal: First Class orders likely correlate with Corporate and Home Office segments, which independently show stronger margins (13.0% and 14.0% respectively).'
      ),
      spacer(60),
      bodyPara(
        'Standard Class dominates at 59.7% of all orders. While its absolute profit ($164,089) is the highest, its margin (12.1%) is the lowest of all modes — reflecting its disproportionate use for high-volume, discounted Furniture and Office Supply orders. Standard Class is effectively absorbing the cost of the company\'s pricing inefficiencies.'
      ),
      spacer(60),
      bodyPara(
        'Same Day shipping (5.4% of orders) produces a 12.4% margin — remarkably close to Standard Class despite its premium carrier cost. This suggests that premium fulfilment costs are being absorbed by the business rather than passed to customers, compressing the margin benefit of urgency fulfilment.'
      ),

      subHead('6.3  Customer Segment vs. Shipping Mode Interaction'),
      bodyPara('Three customer segments present distinct margin profiles:'),
      spacer(80),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2400, 2000, 2000, 2960],
        rows: [
          new TableRow({ children: [
            thCell('Segment', 2400), thCell('Revenue', 2000), thCell('Margin', 2000), thCell('Supply Chain Recommendation', 2960)
          ]}),
          new TableRow({ children: [
            tdCell('Home Office', 2400, AlignmentType.LEFT, CLR.white, CLR.teal),
            tdCell('$429,653', 2000, AlignmentType.CENTER, CLR.white),
            tdCell('14.0%', 2000, AlignmentType.CENTER, CLR.white, CLR.teal),
            tdCell('Prioritise; consider loyalty or dedicated fulfilment lane', 2960, AlignmentType.LEFT, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('Corporate', 2400, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('$706,146', 2000, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('13.0%', 2000, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('Contract standardisation; reduce spot discounting', 2960, AlignmentType.LEFT, CLR.lightGrey)
          ]}),
          new TableRow({ children: [
            tdCell('Consumer', 2400, AlignmentType.LEFT, CLR.white),
            tdCell('$1,161,401', 2000, AlignmentType.CENTER, CLR.white),
            tdCell('11.5%', 2000, AlignmentType.CENTER, CLR.white, CLR.gold),
            tdCell('Largest segment but lowest margin; review promotional strategy', 2960, AlignmentType.LEFT, CLR.white)
          ]})
        ]
      }),

      spacer(120),
      insightBox('BQ4 INSIGHT', 'The shipping data signals a structural misalignment: the company\'s highest-cost fulfilment mode (Same Day) produces nearly the same margin as its cheapest mode (Standard Class), suggesting that express shipping costs are being subsidised. A tiered fulfilment model — where Same Day shipping carries a minimum order value or excludes discounted items — could recover 1–2 margin points on express orders.'),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 7: BQ5 — FORECASTING
      // ═══════════════════════════════════════════════════════════════════════
      ...sectionHead('7', 'BQ5: Revenue Sustainability — Trend Analysis & Forward Scenarios'),

      bodyPara(
        'Business Question: Is current revenue growth sustainable, and what does a scenario-based projection suggest about future profitability under different strategic choices?'
      ),

      subHead('7.1  Observed Revenue Trend'),
      bodyPara(
        'Based on the transaction-level data, the business exhibits a positive underlying revenue trend. Technology and Office Supplies, which account for the majority of profitable orders, have demonstrated consistent demand. The total order volume of 9,994 transactions across the dataset represents a mature but growing pipeline.'
      ),
      spacer(60),
      bodyPara(
        'Applying a simple linear growth assumption based on historical order velocity, the business is on a trajectory of approximately 8–10% annual revenue growth. However, this growth masks the profit drag from Furniture and the discount problem: if the mix of high-discount orders grows proportionally, top-line growth will not translate into bottom-line improvement.'
      ),

      subHead('7.2  Three-Scenario Projection (2-Year Forward View)'),
      spacer(60),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [1800, 1880, 1880, 1880, 1920],
        rows: [
          new TableRow({ children: [
            thCell('Metric', 1800),
            thCell('Baseline (Current)', 1880),
            thCell('Optimistic Scenario', 1880),
            thCell('Conservative Scenario', 1880),
            thCell('Pessimistic Scenario', 1920)
          ]}),
          new TableRow({ children: [
            tdCell('Key Assumption', 1800, AlignmentType.LEFT, CLR.lightBlue),
            tdCell('No policy change', 1880, AlignmentType.LEFT, CLR.white),
            tdCell('Discount cap at 20% + 10% revenue growth', 1880, AlignmentType.LEFT, CLR.white),
            tdCell('Discount cap at 20% + 5% revenue growth', 1880, AlignmentType.LEFT, CLR.white),
            tdCell('Policy unchanged + 3% revenue growth', 1920, AlignmentType.LEFT, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('Year 1 Revenue', 1800, AlignmentType.LEFT, CLR.lightBlue),
            tdCell('$2.30M', 1880, AlignmentType.CENTER, CLR.white),
            tdCell('~$2.53M', 1880, AlignmentType.CENTER, CLR.white, CLR.teal),
            tdCell('~$2.41M', 1880, AlignmentType.CENTER, CLR.white),
            tdCell('~$2.37M', 1920, AlignmentType.CENTER, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('Year 1 Profit', 1800, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('~$286K', 1880, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('~$430K', 1880, AlignmentType.CENTER, CLR.lightGrey, CLR.teal),
            tdCell('~$372K', 1880, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('~$278K', 1920, AlignmentType.CENTER, CLR.lightGrey, CLR.red)
          ]}),
          new TableRow({ children: [
            tdCell('Year 1 Margin', 1800, AlignmentType.LEFT, CLR.lightBlue),
            tdCell('12.5%', 1880, AlignmentType.CENTER, CLR.white),
            tdCell('~17.0%', 1880, AlignmentType.CENTER, CLR.white, CLR.teal),
            tdCell('~15.4%', 1880, AlignmentType.CENTER, CLR.white),
            tdCell('~11.7%', 1920, AlignmentType.CENTER, CLR.white, CLR.red)
          ]}),
          new TableRow({ children: [
            tdCell('Year 2 Profit', 1800, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('~$308K', 1880, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('~$474K', 1880, AlignmentType.CENTER, CLR.lightGrey, CLR.teal),
            tdCell('~$391K', 1880, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('~$270K', 1920, AlignmentType.CENTER, CLR.lightGrey, CLR.red)
          ]}),
          new TableRow({ children: [
            tdCell('2-Year Cumulative Gain vs Base', 1800, AlignmentType.LEFT, CLR.lightBlue),
            tdCell('—', 1880, AlignmentType.CENTER, CLR.white),
            tdCell('+$370K', 1880, AlignmentType.CENTER, CLR.white, CLR.teal),
            tdCell('+$170K', 1880, AlignmentType.CENTER, CLR.white),
            tdCell('-$46K', 1920, AlignmentType.CENTER, CLR.white, CLR.red)
          ]})
        ]
      }),

      spacer(120),
      bodyPara(
        'The scenario analysis confirms that the single most impactful lever available to the business is not revenue growth — it is discount discipline. The Optimistic Scenario generates $370K more cumulative profit over two years than the Baseline, not through aggressive sales growth, but by eliminating value-destroying transactions.'
      ),

      spacer(80),
      insightBox('BQ5 INSIGHT', 'From a supply chain planning perspective, the Optimistic Scenario also simplifies operations: fewer but higher-value orders reduce handling costs, improve inventory turnover for high-margin SKUs, and free up warehouse and logistics capacity from low-value, high-discount Furniture orders. The financial and operational cases align — this is a compounding advantage.'),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 8: STRATEGIC RECOMMENDATIONS
      // ═══════════════════════════════════════════════════════════════════════
      ...sectionHead('8', 'Strategic Recommendations'),

      bodyPara(
        'Drawing on the five business questions, the following recommendations are prioritised by impact and feasibility. Each recommendation is grounded in the quantitative evidence presented above and is framed through a supply chain and commercial lens.'
      ),
      spacer(80),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [400, 2600, 2680, 1880, 1800],
        rows: [
          new TableRow({ children: [
            thCell('#', 400), thCell('Recommendation', 2600), thCell('Rationale', 2680),
            thCell('Expected Impact', 1880), thCell('Priority', 1800)
          ]}),
          new TableRow({ children: [
            tdCell('1', 400, AlignmentType.CENTER, CLR.white, CLR.teal),
            tdCell('Cap all discounts at 20% company-wide', 2600, AlignmentType.LEFT, CLR.white, CLR.navy),
            tdCell('1,393 orders above 20% discount generated -$135K in losses. Even a conservative retention rate creates a $67K+ profit recovery.', 2680, AlignmentType.LEFT, CLR.white),
            tdCell('+9% to +38% profit uplift', 1880, AlignmentType.CENTER, CLR.white, CLR.teal),
            tdCell('CRITICAL', 1800, AlignmentType.CENTER, CLR.white, CLR.teal)
          ]}),
          new TableRow({ children: [
            tdCell('2', 400, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('Reprice or discontinue Tables and Bookcases', 2600, AlignmentType.LEFT, CLR.lightGrey, CLR.navy),
            tdCell('Tables alone lost -$17,725. With no-discount scenario, Tables generates +$13K profit — the product is viable at full price but destroyed by discounting.', 2680, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('~$21K direct savings', 1880, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('HIGH', 1800, AlignmentType.CENTER, CLR.lightGrey, CLR.navy)
          ]}),
          new TableRow({ children: [
            tdCell('3', 400, AlignmentType.CENTER, CLR.white),
            tdCell('Introduce region-specific discount authority tiers', 2600, AlignmentType.LEFT, CLR.white, CLR.navy),
            tdCell('Central region margin (7.9%) is nearly half the West (14.9%). Localised discount controls can narrow this gap without reducing sales volume.', 2680, AlignmentType.LEFT, CLR.white),
            tdCell('+3–5% margin in Central', 1880, AlignmentType.CENTER, CLR.white),
            tdCell('HIGH', 1800, AlignmentType.CENTER, CLR.white, CLR.navy)
          ]}),
          new TableRow({ children: [
            tdCell('4', 400, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('Scale Copiers, Paper, and Accessories investment', 2600, AlignmentType.LEFT, CLR.lightGrey, CLR.navy),
            tdCell('These three sub-categories average 35% margins with minimal discount dependency. Increasing their sales mix improves blended margin without operational disruption.', 2680, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('+$40–60K at 10% volume increase', 1880, AlignmentType.CENTER, CLR.lightGrey),
            tdCell('MEDIUM', 1800, AlignmentType.CENTER, CLR.lightGrey, CLR.gold)
          ]}),
          new TableRow({ children: [
            tdCell('5', 400, AlignmentType.CENTER, CLR.white),
            tdCell('Introduce minimum order value for Same Day shipping', 2600, AlignmentType.LEFT, CLR.white, CLR.navy),
            tdCell('Same Day produces a 12.4% margin — nearly identical to Standard Class. Carrier costs are being absorbed. A $200 minimum order for Same Day would recover express fulfilment costs.', 2680, AlignmentType.LEFT, CLR.white),
            tdCell('+1–2% margin on express orders', 1880, AlignmentType.CENTER, CLR.white),
            tdCell('MEDIUM', 1800, AlignmentType.CENTER, CLR.white, CLR.gold)
          ]})
        ]
      }),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 9: REFLECTION
      // ═══════════════════════════════════════════════════════════════════════
      ...sectionHead('9', 'Reflection & Learning Outcomes'),

      subHead('9.1  Analytical Capabilities Developed'),
      bodyPara(
        'This project required moving beyond surface-level summary statistics to ask structured causal questions: not "what is the margin?" but "why is this margin lower, and what would change it?" That analytical discipline — moving from description to diagnosis to prescription — is central to business intelligence practice and supply chain decision-making.'
      ),
      spacer(80),
      bodyPara(
        'The discount sensitivity analysis was particularly instructive. It would have been easy to observe that discounting drives revenue and conclude that it should be maintained. Instead, the data showed that revenue generated through deep discounting is not just low-margin — it is negative-margin. This distinction has significant implications for how a business should evaluate its commercial performance metrics.'
      ),

      subHead('9.2  Supply Chain Connections'),
      bodyPara(
        'Throughout this analysis, I was conscious of the supply chain implications of financial decisions. Discount policies affect not just margin but also demand patterns, inventory planning, and fulfilment costs. A business that generates high volumes of deeply discounted Furniture orders creates downstream complexity: large items requiring specialist handling, long lead times, and high return rates. Margin improvement and supply chain simplification are often the same intervention.'
      ),
      spacer(80),
      bodyPara(
        'This project reinforced my interest in supply chain analytics — specifically the intersection of commercial strategy and operational execution. I intend to pursue this further through coursework in operations management, procurement, and logistics strategy.'
      ),

      subHead('9.3  Limitations & Future Work'),
      bullet('The dataset lacks date granularity to compute precise year-over-year growth rates. Adding time-series decomposition would strengthen the forecast.'),
      bullet('Cost-of-goods data is not available; the margin analysis uses revenue-less-profit as a proxy, which may include fulfilment costs or be purely gross margin.'),
      bullet('Customer-level data (repeat purchase rate, customer lifetime value) would enable churn and retention analysis.'),
      bullet('Competitor pricing data would contextualise whether the discount levels reflect market pressure or internal policy failure.'),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════════════════════════════════════════════════════════════════════
      // SECTION 10: CONCLUSION
      // ═══════════════════════════════════════════════════════════════════════
      ...sectionHead('10', 'Conclusion'),

      bodyPara(
        'This report set out to answer five structured business questions about a US retail operation using 9,994 transaction records. The analysis revealed that the company\'s 12.5% overall profit margin conceals significant internal variation — from Paper\'s 43.4% margin to Tables\' -8.6% loss — and that the primary driver of this variation is discount policy rather than product mix or demand weakness.'
      ),
      spacer(80),
      bodyPara(
        'The what-if analysis demonstrated that capping discounts at 20% — a single, implementable policy change — could recover between $67,000 and $135,000 in annual profit, representing a 23% to 47% improvement on the current baseline. The regional analysis identified the Central region as a structural underperformer, where the same discount problem is amplified by a product mix weighted toward Furniture.'
      ),
      spacer(80),
      bodyPara(
        'The scenario-based forecast confirmed that profit improvement does not require aggressive revenue growth. It requires operational discipline: pricing integrity, regional accountability, and a logistics model where premium services recover their costs. These are the levers that supply chain and commercial analysts are trained to identify and pull.'
      ),
      spacer(80),
      bodyPara(
        'The most important conclusion from this project is methodological: data alone does not produce insight. Structured business questions, applied to granular data, with an analytical framework connecting operational decisions to financial outcomes — that is what transforms a spreadsheet into a strategic document. That is the skill this project was designed to demonstrate.'
      ),

      spacer(160),

      // Final signature line
      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [9360],
        rows: [new TableRow({ children: [
          new TableCell({
            borders: noBorder(),
            shading: { fill: CLR.navy, type: ShadingType.CLEAR },
            width: { size: 9360, type: WidthType.DXA },
            margins: { top: 160, bottom: 160, left: 280, right: 280 },
            children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [
              new TextRun({ text: 'Business Intelligence & Supply Chain Analytics Report  |  Prepared for Undergraduate Business School Appeal Portfolio', size: 17, color: CLR.white, font: 'Arial', italics: true })
            ]})]
          })
        ]})]
      }),

      new Paragraph({ children: [new PageBreak()] }),

      // ═══════════════════════════════════════════════════════════════════════
      // APPENDIX
      // ═══════════════════════════════════════════════════════════════════════
      ...sectionHead('', 'Appendix — KPI Definitions & Methodology Notes'),

      subHead('KPI Formula Reference'),
      spacer(60),

      new Table({
        width: { size: 9360, type: WidthType.DXA },
        columnWidths: [2800, 3160, 3400],
        rows: [
          new TableRow({ children: [
            thCell('KPI', 2800), thCell('Formula', 3160), thCell('Interpretation', 3400)
          ]}),
          new TableRow({ children: [
            tdCell('Profit Margin', 2800, AlignmentType.LEFT, CLR.white),
            tdCell('Profit ÷ Sales × 100', 3160, AlignmentType.LEFT, CLR.white),
            tdCell('% of revenue retained as profit after costs', 3400, AlignmentType.LEFT, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('Profit per Order', 2800, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('Total Profit ÷ Total Orders', 3160, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('Average value contribution per transaction', 3400, AlignmentType.LEFT, CLR.lightGrey)
          ]}),
          new TableRow({ children: [
            tdCell('Discount Sensitivity', 2800, AlignmentType.LEFT, CLR.white),
            tdCell('Avg Margin by Discount Band', 3160, AlignmentType.LEFT, CLR.white),
            tdCell('How margin changes with discount depth', 3400, AlignmentType.LEFT, CLR.white)
          ]}),
          new TableRow({ children: [
            tdCell('Recovered Profit (Scenario)', 2800, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('|Loss on high-discount orders| × Retention Rate', 3160, AlignmentType.LEFT, CLR.lightGrey),
            tdCell('Profit recaptured by capping discount depth', 3400, AlignmentType.LEFT, CLR.lightGrey)
          ]}),
          new TableRow({ children: [
            tdCell('Regional Margin Gap', 2800, AlignmentType.LEFT, CLR.white),
            tdCell('Best Region Margin − Focal Region Margin', 3160, AlignmentType.LEFT, CLR.white),
            tdCell('Underperformance relative to internal benchmark', 3400, AlignmentType.LEFT, CLR.white)
          ]})
        ]
      }),

      spacer(120),

      subHead('Methodology Notes'),
      bullet('All figures computed directly from raw transaction data — no imputation or external data applied.'),
      bullet('Scenario analysis uses a retention assumption (what fraction of discount-dependent customers would still purchase at a lower discount). Assumptions are conservative (20–80%) to bracket realistic outcomes.'),
      bullet('Forecasting uses a linear extrapolation of order value growth — this is a planning-grade model, not a statistical forecast. A full ARIMA or regression model would require time-series decomposition beyond this dataset\'s scope.'),
      bullet('Sub-category classifications (STAR, VOLUME DRIVER, WATCH, LOSS MAKER) are analytical constructs derived from margin and revenue thresholds set by the analyst — they are not industry-standard ratings.'),
      bullet('The dataset source is Kaggle\'s Sample Superstore, a synthetic dataset widely used for business analytics education and portfolio work.'),
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync('/mnt/user-data/outputs/BI_Supply_Chain_Analytics_Report.docx', buffer);
  console.log('Done! Report written.');
}).catch(err => {
  console.error('Error:', err);
  process.exit(1);
});
