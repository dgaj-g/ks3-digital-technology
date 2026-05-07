/**
 * Generate AppDen_Workbook.docx — printable A4 student planning booklet.
 *
 * Run: node build_workbook_docx.js
 */
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun,
  Header, Footer, AlignmentType, PageOrientation, LevelFormat,
  TabStopType, TabStopPosition, HeadingLevel, BorderStyle, WidthType, ShadingType,
  VerticalAlign, PageNumber, PageBreak,
} = require('docx');

const HERE = __dirname;
const OUT = path.join(HERE, 'AppDen_Workbook.docx');
const LOGO = path.join(HERE, 'school-logo.png');
const SCHOOL = "St Mary's Grammar School, Magherafelt";

// A4 in DXA (1440 = 1 inch). 1" margins.
const PAGE_W = 11906;
const PAGE_H = 16838;
const MARGIN = 1080; // 0.75"
const CONTENT_W = PAGE_W - MARGIN * 2; // = 9746 DXA

// Colours
const PURPLE = "302B63";
const GOLD = "C19A00";
const NAVY = "0F0C29";
const MUTED = "888899";
const TEXT = "222233";
const LIGHT_BG = "F8F8FC";
const DIVIDER = "C9C9D0";

// Helpers ===============================================
const border = (size = 4, color = DIVIDER) => ({ style: BorderStyle.SINGLE, size, color });
const allBorders = (size = 4, color = DIVIDER) => ({
  top: border(size, color), bottom: border(size, color),
  left: border(size, color), right: border(size, color),
});
const noBorders = {
  top: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  bottom: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  left: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
  right: { style: BorderStyle.NONE, size: 0, color: "FFFFFF" },
};

const text = (s, opts = {}) => new TextRun({ text: s, font: "Arial", ...opts });
const para = (s, opts = {}) => new Paragraph({ children: [text(s, opts.run || {})], ...(opts.para || {}) });
const space = (n = 1) => Array.from({ length: n }, () => new Paragraph({ children: [text("")] }));

// A label heading (small caps, gold, before a field)
const fieldLabel = (label) => new Paragraph({
  spacing: { before: 160, after: 60 },
  children: [text(label.toUpperCase(), { bold: true, size: 18, color: GOLD })],
});

// A short hint line
const hint = (s) => new Paragraph({
  spacing: { after: 60 },
  children: [text(s, { size: 18, italics: true, color: MUTED })],
});

// A writing line (empty paragraph with bottom border)
const writeLine = (count = 1) => Array.from({ length: count }, () => new Paragraph({
  spacing: { before: 220, after: 60 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: DIVIDER } },
  children: [text("")],
}));

// A writing box (single-cell table, set height)
const writeBox = (heights = [600], shaded = false) => new Table({
  width: { size: CONTENT_W, type: WidthType.DXA },
  columnWidths: [CONTENT_W],
  rows: heights.map(h => new TableRow({
    height: { value: h, rule: "atLeast" },
    children: [new TableCell({
      borders: allBorders(8, DIVIDER),
      width: { size: CONTENT_W, type: WidthType.DXA },
      shading: shaded ? { fill: LIGHT_BG, type: ShadingType.CLEAR } : undefined,
      margins: { top: 80, bottom: 80, left: 120, right: 120 },
      children: [new Paragraph({ children: [text("")] })],
    })],
  })),
});

// Tick checklist items
const tick = (s) => new Paragraph({
  spacing: { before: 80, after: 40 },
  children: [text("☐  ", { size: 22 }), text(s, { size: 22 })],
});

// Section heading inside a stage
const subhead = (s) => new Paragraph({
  spacing: { before: 120, after: 80 },
  children: [text(s, { bold: true, size: 22, color: PURPLE })],
});

// Page heading for a stage
const stagePage = (num, title, subtitle) => [
  new Paragraph({
    pageBreakBefore: num > 0,  // Stage 1 begins after cover via page break elsewhere
    spacing: { after: 60 },
    children: [
      text(`STAGE ${num} OF 9`, { bold: true, size: 18, color: GOLD }),
    ],
  }),
  new Paragraph({
    spacing: { after: 60 },
    children: [text(title, { bold: true, size: 36, color: PURPLE })],
    border: { bottom: { style: BorderStyle.SINGLE, size: 18, color: GOLD } },
  }),
  new Paragraph({
    spacing: { before: 120, after: 240 },
    children: [text(subtitle, { size: 22, italics: true, color: MUTED })],
  }),
];

// Two-column writing area (table)
const twoCol = (leftChildren, rightChildren) => new Table({
  width: { size: CONTENT_W, type: WidthType.DXA },
  columnWidths: [Math.floor(CONTENT_W / 2) - 60, Math.floor(CONTENT_W / 2) - 60],
  rows: [new TableRow({
    children: [
      new TableCell({
        borders: noBorders,
        width: { size: Math.floor(CONTENT_W / 2) - 60, type: WidthType.DXA },
        margins: { top: 0, bottom: 0, left: 0, right: 120 },
        children: leftChildren,
      }),
      new TableCell({
        borders: noBorders,
        width: { size: Math.floor(CONTENT_W / 2) - 60, type: WidthType.DXA },
        margins: { top: 0, bottom: 0, left: 120, right: 0 },
        children: rightChildren,
      }),
    ],
  })],
});

// =======================================================
// COVER PAGE
// =======================================================
const cover = [
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 600, after: 240 },
    children: [
      new ImageRun({
        type: "png",
        data: fs.readFileSync(LOGO),
        transformation: { width: 130, height: 154 },
        altText: { title: "School crest", description: "School crest", name: "crest" },
      }),
    ],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 240 },
    children: [text(SCHOOL, { bold: true, size: 24, color: PURPLE })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 600, after: 120 },
    children: [text("⚡ THE BIG PITCH", { bold: true, size: 22, color: GOLD })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 240 },
    children: [text("App Den", { bold: true, size: 96, color: PURPLE })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 600 },
    children: [text("Student Planning Workbook", { size: 28, italics: true, color: MUTED })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 360 },
    children: [text(
      "Your team's planning workbook. Everything you decide, design and write goes in here. Bring it to every lesson.",
      { size: 22, color: TEXT })],
  }),

  // Team info table
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [CONTENT_W],
    rows: [
      ["Team / Start-up Name"],
      ["Member 1"],
      ["Member 2"],
      ["Member 3"],
      ["Member 4"],
      ["Your Role on the Team"],
      ["Class / Teacher"],
    ].map(([label]) => new TableRow({
      height: { value: 700, rule: "atLeast" },
      children: [new TableCell({
        borders: allBorders(8, DIVIDER),
        width: { size: CONTENT_W, type: WidthType.DXA },
        margins: { top: 100, bottom: 80, left: 200, right: 200 },
        children: [
          new Paragraph({
            spacing: { after: 80 },
            children: [text(label.toUpperCase(), { bold: true, size: 18, color: GOLD })],
          }),
          new Paragraph({ children: [text("")] }),
        ],
      })],
    })),
  }),
];

// =======================================================
// STAGE 1 — Find the Problem
// =======================================================
const stage1 = [
  ...stagePage(1, "Find the Problem", "Every great app fixes something annoying. Decide what yours fixes."),

  fieldLabel("10 real-world problems people face"),
  hint("School, home, hobbies, planet, friends, money, fitness, mental health…"),
  ...writeLine(10),

  fieldLabel("Our chosen problem"),
  hint('Write it as: "People struggle to ____ because ____."'),
  writeBox([800], true),

  fieldLabel("Who is affected?"),
  hint("50+ words on who has this problem and how often."),
  writeBox([1600], true),

  fieldLabel("Evidence — 3 interviews"),
  hint("Ask 3 classmates / family members about this problem. Write their actual words."),
  subhead("Person 1 (name + age)"),
  ...writeLine(2),
  subhead("Person 2 (name + age)"),
  ...writeLine(2),
  subhead("Person 3 (name + age)"),
  ...writeLine(2),

  fieldLabel("Two competitor apps that try to fix this"),
  subhead("App 1 — Name + what's missing"),
  ...writeLine(3),
  subhead("App 2 — Name + what's missing"),
  ...writeLine(3),
];

// =======================================================
// STAGE 2 — Design Your User
// =======================================================
const stage2 = [
  ...stagePage(2, "Design Your User", "You can't design for everyone. Pick the people who need this app most."),

  fieldLabel("Target audience"),
  ...writeLine(4),

  fieldLabel("User persona — invent a fictional user"),
  subhead("First name, age, school / job"),
  ...writeLine(2),
  subhead("Hobbies"),
  ...writeLine(2),
  subhead("A typical day (their routine)"),
  ...writeLine(3),
  subhead("Biggest frustration in life"),
  ...writeLine(2),
  subhead("Favourite 3 apps right now"),
  ...writeLine(3),
  subhead("Why would THIS person download our app?"),
  ...writeLine(3),

  fieldLabel("Persona picture"),
  hint("Draw or stick a photo of what your persona looks like."),
  writeBox([3200], true),
];

// =======================================================
// STAGE 3 — Brand the App
// =======================================================
const stage3 = [
  ...stagePage(3, "Brand the App", "First impressions matter. Investors decide in seconds."),

  fieldLabel("Five possible app names"),
  ...writeLine(5),

  fieldLabel("Final chosen name"),
  ...writeLine(1),
  hint("Why this name?"),
  ...writeLine(2),
  hint("Have you Googled it to check no real app already has it? ☐ Yes — what came up?"),
  ...writeLine(2),

  fieldLabel("Tagline / slogan"),
  hint("Under 10 words. Snappy and memorable."),
  writeBox([700], true),

  fieldLabel("Logo design"),
  hint("Sketch your logo here. Final version can be made in PowerPoint later."),
  writeBox([2800], true),

  fieldLabel("Three-colour palette"),
  hint("Name or HEX code for each."),
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [Math.floor(CONTENT_W / 3), Math.floor(CONTENT_W / 3), CONTENT_W - 2 * Math.floor(CONTENT_W / 3)],
    rows: [new TableRow({
      height: { value: 1400, rule: "atLeast" },
      children: [
        new TableCell({ borders: allBorders(8, DIVIDER), width: { size: Math.floor(CONTENT_W / 3), type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [text("Colour 1", { color: MUTED, size: 18 })] })] }),
        new TableCell({ borders: allBorders(8, DIVIDER), width: { size: Math.floor(CONTENT_W / 3), type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [text("Colour 2", { color: MUTED, size: 18 })] })] }),
        new TableCell({ borders: allBorders(8, DIVIDER), width: { size: CONTENT_W - 2 * Math.floor(CONTENT_W / 3), type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [text("Colour 3", { color: MUTED, size: 18 })] })] }),
      ],
    })],
  }),
  hint("Why these colours? (mood / feeling)"),
  ...writeLine(2),
];

// =======================================================
// STAGE 4 — Plan the Features
// =======================================================
const stage4 = [
  ...stagePage(4, "Plan the Features", "What can a user actually do? Be specific. Vague features lose marks."),

  fieldLabel("5 must-have features"),
  hint("Each feature + a sentence on what exactly it does."),
  ...[1, 2, 3, 4, 5].flatMap(n => [
    subhead(`Feature ${n}`),
    ...writeLine(2),
  ]),

  fieldLabel("3 nice-to-have features (for v2.0)"),
  ...writeLine(3),

  fieldLabel("2 unique selling points (USPs)"),
  hint("Things only YOUR app has — no competitor offers these."),
  subhead("USP 1"),
  ...writeLine(2),
  subhead("USP 2"),
  ...writeLine(2),

  fieldLabel("\"Why use our app instead of [competitor]?\""),
  writeBox([1600], true),
];

// =======================================================
// STAGE 5 — Sketch the Screens
// =======================================================
const stage5 = [
  ...stagePage(5, "Sketch the Screens", "Wireframes are the blueprints of your app. Six minimum."),

  hint("Tip: use the AppDen_Wireframe_Template.pptx file for a polished version with phone-shaped screens. Use this page to plan the labels and content for each screen."),
  ...space(1),

  ...[
    ["1", "Login / Sign-Up"],
    ["2", "Home / Main Menu"],
    ["3", "Main Feature in Use"],
    ["4", "Settings / Profile"],
    ["5", "Your Choice — name it: ____________________"],
    ["6", "Your Choice — name it: ____________________"],
  ].flatMap(([n, name]) => [
    subhead(`Screen ${n} · ${name}`),
    hint("What does this screen do? What's on it? (1–2 sentences)"),
    ...writeLine(3),
  ]),

  fieldLabel("User journey"),
  hint("In words: a user opens the app and… (describe the path from login to completing the main task)."),
  writeBox([2400], true),
];

// =======================================================
// STAGE 6 — Make Money
// =======================================================
const stage6 = [
  ...stagePage(6, "Make Money", "Investors want their money back — with profit."),

  fieldLabel("Our monetisation model — tick ONE"),
  tick("Free with adverts"),
  tick("Freemium (free app, paid extras / premium upgrade)"),
  tick("Subscription (monthly or yearly fee)"),
  tick("One-off paid app (pay once to download)"),
  tick("In-app purchases (buy items / coins / features inside the app)"),

  fieldLabel("The price"),
  hint("£X per month? £X to download? Free + £X premium?"),
  ...writeLine(1),

  fieldLabel("Why this model suits our audience"),
  writeBox([1600], true),

  fieldLabel("Money estimate"),
  hint("If 1,000 people downloaded the app in month 1, how much money would you make?"),
  subhead("Working out"),
  ...writeLine(3),
  subhead("Total estimated earnings in month 1: £"),
  ...writeLine(1),
];

// =======================================================
// STAGE 7 — Plan the Marketing
// =======================================================
const stage7 = [
  ...stagePage(7, "Plan the Marketing", "An app with no marketing dies on day one."),

  fieldLabel("Campaign name"),
  hint('e.g. "#TidyTheRoom Challenge"'),
  ...writeLine(1),

  fieldLabel("Three advertising platforms (with reasons)"),
  ...[1, 2, 3].flatMap(n => [
    subhead(`${n} · Platform`),
    ...writeLine(1),
    hint("Why this platform?"),
    ...writeLine(2),
  ]),

  fieldLabel("Mock social media post"),
  hint("Caption (full text as it would appear)"),
  writeBox([1600], true),
  hint("Image idea (sketch or describe)"),
  writeBox([1800], true),

  fieldLabel("Launch day idea"),
  hint("One exciting thing on day 1 that gets people talking."),
  writeBox([1200], true),
];

// =======================================================
// STAGE 8 — Build the Pitch Deck
// =======================================================
const stage8 = [
  ...stagePage(8, "Build the Pitch Deck", "12 required slides. Same brand colours. Who's speaking on each?"),

  hint("Tip: open AppDen_Pitch_Template.pptx — it has all 12 slides pre-laid-out and on-brand. Use this page to plan who speaks on each one."),
  ...space(1),

  // Speaker plan table
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [800, CONTENT_W - 800 - 2400, 2400],
    rows: [
      new TableRow({
        tableHeader: true,
        children: [
          new TableCell({ borders: allBorders(8, PURPLE), shading: { fill: PURPLE, type: ShadingType.CLEAR }, width: { size: 800, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [text("Slide", { bold: true, size: 18, color: "FFFFFF" })] })] }),
          new TableCell({ borders: allBorders(8, PURPLE), shading: { fill: PURPLE, type: ShadingType.CLEAR }, width: { size: CONTENT_W - 800 - 2400, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [text("Title / Content", { bold: true, size: 18, color: "FFFFFF" })] })] }),
          new TableCell({ borders: allBorders(8, PURPLE), shading: { fill: PURPLE, type: ShadingType.CLEAR }, width: { size: 2400, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [text("Speaker", { bold: true, size: 18, color: "FFFFFF" })] })] }),
        ],
      }),
      ...[
        ["1", "Title — App name, logo, tagline, team"],
        ["2", "The Problem"],
        ["3", "Our Solution"],
        ["4", "Meet the Team"],
        ["5", "Target User / Persona"],
        ["6", "App Walkthrough (3 screens)"],
        ["7", "Key Features"],
        ["8", "What Makes Us Different (USPs)"],
        ["9", "The Market"],
        ["10", "How We Make Money"],
        ["11", "Marketing Plan"],
        ["12", "The Ask / Closing"],
      ].map(([n, content]) => new TableRow({
        height: { value: 600, rule: "atLeast" },
        children: [
          new TableCell({ borders: allBorders(4, DIVIDER), width: { size: 800, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [text(n, { bold: true, color: PURPLE, size: 22 })] })] }),
          new TableCell({ borders: allBorders(4, DIVIDER), width: { size: CONTENT_W - 800 - 2400, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [text(content, { size: 20 })] })] }),
          new TableCell({ borders: allBorders(4, DIVIDER), width: { size: 2400, type: WidthType.DXA }, margins: { top: 80, bottom: 80, left: 120, right: 120 }, children: [new Paragraph({ children: [text("")] })] }),
        ],
      })),
    ],
  }),

  fieldLabel("Deck build checklist"),
  tick("All 12 slides present and in order"),
  tick("Brand colours and fonts used on every slide"),
  tick("Logo on the title and closing slides"),
  tick("No slide has more than 30 words on it"),
  tick("At least one transition / animation used (not too many!)"),
  tick("Every team member named on title and team slides"),
  tick("File saved as AppName_Pitch.pptx"),
];

// =======================================================
// STAGE 9 — Rehearse & Pitch
// =======================================================
const stage9 = [
  ...stagePage(9, "Rehearse & Pitch", "The deck is half of it. The pitch is your team selling the dream."),

  fieldLabel("Two timed rehearsals — target: 5 to 7 minutes"),
  subhead("Rehearsal 1"),
  hint("Time taken:"),
  ...writeLine(1),
  hint("What went well:"),
  ...writeLine(2),
  hint("What to fix:"),
  ...writeLine(2),

  subhead("Rehearsal 2"),
  hint("Time taken:"),
  ...writeLine(1),
  hint("What went well:"),
  ...writeLine(2),
  hint("What to fix:"),
  ...writeLine(2),

  fieldLabel("Three predicted audience questions + our answers"),
  ...[1, 2, 3].flatMap(n => [
    subhead(`Q${n}`),
    ...writeLine(1),
    hint("Our answer:"),
    ...writeLine(3),
  ]),

  fieldLabel("Pitch day final checklist"),
  tick("Cue cards prepared (no full scripts in hand)"),
  tick("Every team member knows their slides"),
  tick("PowerPoint opens correctly on the classroom computer"),
  tick("Backup copy on USB / email / OneDrive"),
  tick("Team agreement: stand confidently, speak clearly, look at audience not screen"),
];

// =======================================================
// HEADER & FOOTER
// =======================================================
const header = new Header({
  children: [
    new Paragraph({
      tabStops: [
        { type: TabStopType.RIGHT, position: 9746 },
      ],
      children: [
        text("APP DEN · WORKBOOK", { bold: true, size: 16, color: PURPLE }),
        text("\t" + SCHOOL, { size: 16, color: MUTED }),
      ],
      border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: GOLD, space: 4 } },
    }),
  ],
});

const footer = new Footer({
  children: [
    new Paragraph({
      alignment: AlignmentType.CENTER,
      children: [
        text("Page ", { size: 16, color: MUTED }),
        new TextRun({ children: [PageNumber.CURRENT], size: 16, color: MUTED }),
        text(" — App Den, The Big Pitch", { size: 16, color: MUTED }),
      ],
    }),
  ],
});

// =======================================================
// DOCUMENT
// =======================================================
const doc = new Document({
  creator: "App Den",
  title: "App Den — Student Workbook",
  description: "Year 10 Digital Technology group project workbook",
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      {
        id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 36, bold: true, font: "Arial", color: PURPLE },
        paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 0 },
      },
    ],
  },
  sections: [{
    properties: {
      page: {
        size: { width: PAGE_W, height: PAGE_H, orientation: PageOrientation.PORTRAIT },
        margin: { top: MARGIN, right: MARGIN, bottom: MARGIN, left: MARGIN, header: 540, footer: 540 },
      },
    },
    headers: { default: header },
    footers: { default: footer },
    children: [
      ...cover,
      ...stage1,
      ...stage2,
      ...stage3,
      ...stage4,
      ...stage5,
      ...stage6,
      ...stage7,
      ...stage8,
      ...stage9,
    ],
  }],
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(OUT, buf);
  console.log(`Saved: ${OUT}`);
  console.log(`Size: ${(buf.length / 1024).toFixed(1)} KB`);
});
