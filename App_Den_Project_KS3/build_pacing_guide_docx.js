/**
 * Generate AppDen_Teacher_Pacing_Guide.docx — private teacher lesson plan.
 *
 * Run: node build_pacing_guide_docx.js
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
const OUT = path.join(HERE, 'AppDen_Teacher_Pacing_Guide.docx');
const LOGO = path.join(HERE, 'school-logo.png');
const SCHOOL = "St Mary's Grammar School, Magherafelt";

// A4
const PAGE_W = 11906;
const PAGE_H = 16838;
const MARGIN = 1080;
const CONTENT_W = PAGE_W - MARGIN * 2;

// Colours
const PURPLE = "302B63";
const GOLD = "C19A00";
const RED = "C0392B";
const GREEN = "2E8B3A";
const ORANGE = "C97A00";
const BLUE = "2980B9";
const MUTED = "666677";
const TEXT = "222233";
const LIGHT_BG = "FAFAFD";
const DIVIDER = "E0E0EA";
const HEAD_BG_TINT = "FFFBE6"; // light gold

// Helpers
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
const para = (s, runOpts = {}, paraOpts = {}) => new Paragraph({
  ...paraOpts,
  children: [text(s, runOpts)],
});

// Lesson title row table (gold strip with number)
const lessonHeader = (num, title, focus, stages) => new Table({
  width: { size: CONTENT_W, type: WidthType.DXA },
  columnWidths: [1100, CONTENT_W - 1100 - 2400, 2400],
  rows: [new TableRow({
    height: { value: 900, rule: "atLeast" },
    children: [
      // Big number
      new TableCell({
        borders: allBorders(8, PURPLE),
        shading: { fill: GOLD, type: ShadingType.CLEAR },
        width: { size: 1100, type: WidthType.DXA },
        verticalAlign: VerticalAlign.CENTER,
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [text("LESSON", { bold: true, size: 14, color: PURPLE })],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [text(String(num), { bold: true, size: 56, color: PURPLE })],
          }),
        ],
      }),
      // Title block
      new TableCell({
        borders: allBorders(8, PURPLE),
        shading: { fill: PURPLE, type: ShadingType.CLEAR },
        width: { size: CONTENT_W - 1100 - 2400, type: WidthType.DXA },
        verticalAlign: VerticalAlign.CENTER,
        margins: { top: 80, bottom: 80, left: 240, right: 120 },
        children: [
          new Paragraph({
            children: [text(title, { bold: true, size: 28, color: "FFFFFF" })],
          }),
          new Paragraph({
            spacing: { before: 80 },
            children: [text(focus, { bold: true, size: 16, color: GOLD })],
          }),
        ],
      }),
      // Stages
      new TableCell({
        borders: allBorders(8, PURPLE),
        shading: { fill: PURPLE, type: ShadingType.CLEAR },
        width: { size: 2400, type: WidthType.DXA },
        verticalAlign: VerticalAlign.CENTER,
        margins: { top: 80, bottom: 80, left: 120, right: 120 },
        children: [
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [text("STAGES", { bold: true, size: 14, color: GOLD })],
          }),
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [text(stages, { bold: true, size: 22, color: "FFFFFF" })],
          }),
        ],
      }),
    ],
  })],
});

// Timing block (yellow-tinted)
const timing = (lines) => new Table({
  width: { size: CONTENT_W, type: WidthType.DXA },
  columnWidths: [CONTENT_W],
  rows: [new TableRow({
    children: [new TableCell({
      borders: {
        top: border(4, GOLD), bottom: border(4, GOLD),
        left: { style: BorderStyle.SINGLE, size: 18, color: GOLD },
        right: border(4, GOLD),
      },
      shading: { fill: HEAD_BG_TINT, type: ShadingType.CLEAR },
      width: { size: CONTENT_W, type: WidthType.DXA },
      margins: { top: 120, bottom: 120, left: 240, right: 240 },
      children: lines.map(([time, body]) => new Paragraph({
        spacing: { before: 40, after: 40 },
        children: [
          text(time, { bold: true, size: 18, color: PURPLE }),
          text("  " + body, { size: 18, color: TEXT }),
        ],
      })),
    })],
  })],
});

// Deliverables (dashed bordered box)
const deliverables = (heading, items) => new Table({
  width: { size: CONTENT_W, type: WidthType.DXA },
  columnWidths: [CONTENT_W],
  rows: [new TableRow({
    children: [new TableCell({
      borders: {
        top: { style: BorderStyle.DASHED, size: 4, color: PURPLE },
        bottom: { style: BorderStyle.DASHED, size: 4, color: PURPLE },
        left: { style: BorderStyle.DASHED, size: 4, color: PURPLE },
        right: { style: BorderStyle.DASHED, size: 4, color: PURPLE },
      },
      shading: { fill: "FFFFFF", type: ShadingType.CLEAR },
      width: { size: CONTENT_W, type: WidthType.DXA },
      margins: { top: 120, bottom: 120, left: 240, right: 240 },
      children: [
        new Paragraph({
          spacing: { after: 80 },
          children: [text(heading, { bold: true, size: 18, color: PURPLE })],
        }),
        ...items.map(item => new Paragraph({
          spacing: { before: 40, after: 40 },
          children: [text("•  ", { size: 20, color: PURPLE, bold: true }), text(item, { size: 20 })],
        })),
      ],
    })],
  })],
});

// Four-panel grid (2x2)
const panel = (color, title, items) => new TableCell({
  borders: {
    top: border(2, DIVIDER),
    bottom: border(2, DIVIDER),
    right: border(2, DIVIDER),
    left: { style: BorderStyle.SINGLE, size: 18, color: color },
  },
  shading: { fill: LIGHT_BG, type: ShadingType.CLEAR },
  width: { size: Math.floor(CONTENT_W / 2) - 60, type: WidthType.DXA },
  margins: { top: 120, bottom: 120, left: 200, right: 200 },
  children: [
    new Paragraph({
      spacing: { after: 80 },
      children: [text(title.toUpperCase(), { bold: true, size: 14, color: color })],
    }),
    ...items.map(item => new Paragraph({
      spacing: { before: 40, after: 40 },
      children: [text("•  ", { size: 18, color: color, bold: true }), text(item, { size: 18 })],
    })),
  ],
});

const panelGrid = (success, watch, intervene, tip) => new Table({
  width: { size: CONTENT_W, type: WidthType.DXA },
  columnWidths: [Math.floor(CONTENT_W / 2) - 60, Math.floor(CONTENT_W / 2) - 60],
  rows: [
    new TableRow({
      cantSplit: true,
      children: [
        panel(GREEN, "✓ What good looks like", success),
        panel(ORANGE, "⚠ Watch for", watch),
      ],
    }),
    new TableRow({
      cantSplit: true,
      children: [
        panel(RED, "🚨 Step in if…", intervene),
        panel(BLUE, "💡 Tip", tip),
      ],
    }),
  ],
});

// =======================================================
// COVER / INTRO
// =======================================================
const cover = [
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 300, after: 240 },
    children: [
      new ImageRun({
        type: "png",
        data: fs.readFileSync(LOGO),
        transformation: { width: 110, height: 130 },
        altText: { title: "School crest", description: "School crest", name: "crest" },
      }),
    ],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 240 },
    children: [text(SCHOOL, { bold: true, size: 22, color: PURPLE })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 240, after: 60 },
    children: [text("🔒 TEACHER ONLY", { bold: true, size: 16, color: RED })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 60 },
    children: [text("App Den — Teacher Pacing Guide", { bold: true, size: 40, color: PURPLE })],
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { after: 360 },
    children: [text("Year 10 · Group Pitch Project · 6 × 50 minutes", { size: 22, italics: true, color: MUTED })],
  }),

  // How to use box
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [CONTENT_W],
    rows: [new TableRow({
      children: [new TableCell({
        borders: allBorders(8, DIVIDER),
        shading: { fill: LIGHT_BG, type: ShadingType.CLEAR },
        width: { size: CONTENT_W, type: WidthType.DXA },
        margins: { top: 200, bottom: 200, left: 280, right: 280 },
        children: [
          new Paragraph({
            spacing: { after: 120 },
            children: [text("HOW TO USE THIS GUIDE", { bold: true, size: 18, color: PURPLE })],
          }),
          new Paragraph({
            spacing: { after: 80 },
            children: [
              text("This is your private lesson-by-lesson plan. Students never see it — they work to the project brief, which gives stages not lessons. This document tells you what each stage ", { size: 20 }),
              text("should look like", { italics: true, size: 20 }),
              text(" by the end of each 50 minutes, what to praise, what to chase, and what to step in on.", { size: 20 }),
            ],
          }),
          new Paragraph({
            children: [
              text("Print one copy", { bold: true, size: 20, color: PURPLE }),
              text(" for your desk. Keep it open during every lesson. Tick off teams as they hit each stage.", { size: 20 }),
            ],
          }),
        ],
      })],
    })],
  }),
];

// =======================================================
// LESSON DATA
// =======================================================
const lessons = [
  {
    num: 1,
    title: "Brief, teams, and the problem",
    focus: "BUY-IN · SET THE TONE · LOCK IN THE PROBLEM",
    stages: "1\nFind the Problem",
    timing: [
      ["0–15 min", "Walk through the brief on the projector. Explain the 5-hour clock, the pitch day, the 100-mark rubric. Read the 9-stage list aloud — emphasise \"you cannot finish this in one lesson\"."],
      ["15–25 min", "Form teams of 3–4. Hand out roles (CEO, Designer, Product, Marketing). Distribute one printed workbook per team."],
      ["25–45 min", "Stage 1 only — brainstorm 10 problems, choose one, write the problem statement."],
      ["45–50 min", "Each team announces their chosen problem. Plenary: which problems are most promising and why?"],
    ],
    deliverables: [
      "A team / start-up name",
      "4 named members with assigned roles",
      "10 brainstormed problems written down",
      "A chosen problem written as a sentence",
    ],
    success: [
      "Specific problem (not \"school is boring\")",
      "Roles assigned to people who'll actually do them",
      "Visible energy and disagreement — they're invested",
    ],
    watch: [
      "Teams that \"agree on everything\" — usually means one student dominates",
      "Wanting to build a Snapchat clone (no real problem solved)",
      "\"We'll figure it out next lesson\" — say no, decide today",
    ],
    intervene: [
      "A team can't agree on a problem after 25 mins — pick from the 20 idea sparks",
      "One student has been silenced — reshuffle roles publicly",
    ],
    tip: [
      "Don't let teams jump to features yet — they always want to. Hold them on the problem.",
      "Snap a photo of every team's chosen problem before they leave so you've got a baseline.",
    ],
  },
  {
    num: 2,
    title: "Audience, persona, and brand identity",
    focus: "FROM IDEA TO IDENTITY",
    stages: "2 + 3\nUser & Branding",
    timing: [
      ["0–10 min", "Recap problems from L1. Show 1–2 famous app personas (Spotify, BeReal) — \"every great app knows its user\"."],
      ["10–25 min", "Stage 2 — workbook page 2. Build the user persona. Insist on a real human picture / drawing."],
      ["25–45 min", "Stage 3 — workbook page 3. Five name candidates → final name + tagline + logo sketch + 3-colour palette."],
      ["45–50 min", "Two teams share their app name + tagline only. Class votes on the catchier one (no commentary on logos yet)."],
    ],
    deliverables: [
      "A complete user persona with picture, age, hobbies, frustrations",
      "A chosen app name (Googled and confirmed unique)",
      "A tagline under 10 words",
      "A logo sketch and a 3-colour palette with HEX codes",
    ],
    success: [
      "Persona feels like a real person (not \"Sam, age 13, likes apps\")",
      "Colour palette has reasoning — not just three favourite colours",
      "Tagline that someone could actually remember",
    ],
    watch: [
      "Names that already exist (Spotify-clone, etc.) — make them Google it",
      "Logos with 6+ colours — pull them back to 3",
      "\"Everyone aged 5 to 95\" target audience — push for specificity",
    ],
    intervene: [
      "The Designer is doing all of Stage 3 alone — branding is a team conversation",
      "A team is still on Stage 1 — give them 10 mins to finalise then move on",
    ],
    tip: [
      "Have coolors.co open on the board — quick palette builder.",
      "Photograph all 4 logo sketches at the end — you'll want them for the deck check in L4.",
    ],
  },
  {
    num: 3,
    title: "Features, USPs and wireframes",
    focus: "WHAT THE APP ACTUALLY DOES",
    stages: "4 + 5\nFeatures & Screens",
    timing: [
      ["0–5 min", "Show two real-app feature lists side by side (e.g. Duolingo vs. Babbel). Difference = USP."],
      ["5–20 min", "Stage 4 — workbook page 4. Five must-haves, three nice-to-haves, two USPs. Hard cap on words per feature."],
      ["20–45 min", "Stage 5 — workbook page 5 OR AppDen_Wireframe_Template.pptx. Six labelled screens + user journey diagram. Insist they sketch first, then refine."],
      ["45–50 min", "Lightning gallery — every team holds up their best screen. 30 seconds each."],
    ],
    deliverables: [
      "5 must-have features, 3 nice-to-haves, 2 USPs (each one-sentence, specific)",
      "6 labelled wireframe screens",
      "A user journey diagram with arrows",
    ],
    success: [
      "Features written like instructions, not adjectives (\"user can scan a barcode\" not \"easy to use\")",
      "USPs that genuinely no competitor has",
      "Six different screens — not 6 versions of the home screen",
    ],
    watch: [
      "\"AI\", \"blockchain\", \"VR\" buzzwords without explanation — push them to plain English",
      "Wireframes that are just rectangles labelled \"stuff\" — demand element names",
      "The Product Manager doing all the wireframes alone",
    ],
    intervene: [
      "A team has no clear main feature — they don't know what the app does. Stop and re-do Stage 1.",
    ],
    tip: [
      "Open the wireframe template on the projector — show how to use the dashed phone canvas.",
      "Banned phrases this lesson: \"and stuff\", \"things like that\", \"etc.\"",
    ],
  },
  {
    num: 4,
    title: "Money, marketing & the deck (part 1)",
    focus: "FROM PLAN TO POWERPOINT",
    stages: "6 + 7 + 8a\nMoney / Marketing / Deck Start",
    timing: [
      ["0–5 min", "Show the pitch template AppDen_Pitch_Template.pptx. Walk through the 12 required slides."],
      ["5–20 min", "Stage 6 (workbook page 6) — monetisation model + £1,000-download estimate. Push them to do the maths."],
      ["20–35 min", "Stage 7 (workbook page 7) — campaign name, 3 platforms, mock post, launch idea."],
      ["35–50 min", "Stage 8 — open the pitch template and start filling slides 1–6 only (Title, Problem, Solution, Team, User, Walkthrough)."],
    ],
    deliverables: [
      "Chosen monetisation model with pricing and reasoning",
      "Money estimate showing the maths",
      "Campaign name + 3 justified platforms + mock social post + launch idea",
      "Slides 1–6 of the pitch deck filled with real content (not placeholders)",
    ],
    success: [
      "Free + ads / Freemium / Subscription chosen for genuine reasons",
      "Marketing platforms picked with reasoning (\"our user is on TikTok at 4pm\")",
      "Title slide already on-brand — colours, logo, names",
    ],
    watch: [
      "\"£99 per month\" subscriptions for a 12-year-old audience — challenge it",
      "Teams choosing TikTok/Instagram/YouTube with the same generic reason",
      "Slides being decorated before content is written",
    ],
    intervene: [
      "A team hasn't started the deck by 35 mins — sit with them, fill slide 1 together",
      "The maths on the £1,000 estimate is wrong — fix it now, not on pitch day",
    ],
    tip: [
      "Don't let them touch animations or transitions yet. Content first.",
      "Save deck files to a shared OneDrive / Teams folder before the bell — half of all \"lost\" pitches happen here.",
    ],
  },
  {
    num: 5,
    title: "Finish the deck and rehearse",
    focus: "POLISH · PRACTICE · PREDICT",
    stages: "8b + 9a\nDeck Finish + Rehearsal",
    timing: [
      ["0–25 min", "Stage 8 cont'd — finish slides 7–12 (Features, USPs, Market, Money, Marketing, The Ask)."],
      ["25–35 min", "Brand consistency check — every slide same fonts, colours, logo on title + closing. Now they can add transitions / one animation."],
      ["35–48 min", "Stage 9 — first timed rehearsal in groups (target 5–7 mins). Workbook page 9: log time, what went well, what to fix. Predict 3 questions."],
      ["48–50 min", "Pitch order draw + classroom set-up plan for L6."],
    ],
    deliverables: [
      "All 12 slides complete and on-brand",
      "One timed rehearsal logged in the workbook",
      "Three predicted questions with prepared answers",
      "Cue cards drafted (no full scripts allowed)",
      "File saved as AppName_Pitch.pptx in the shared folder",
    ],
    success: [
      "Deck looks like one team made it, not four",
      "Rehearsal hit 5–7 mins — too short = no detail; too long = couldn't edit",
      "Cue cards have bullet points, not paragraphs",
    ],
    watch: [
      "One slide that's a wall of text — make them cut it",
      "Animation overload (every word flying in) — kill all but one",
      "Teams who haven't decided who speaks on which slide",
    ],
    intervene: [
      "A team member hasn't been allocated speaking slides — assign them 2 publicly",
      "Rehearsal ran over 9 mins — sit with them, find what to cut",
      "File missing from shared folder by end of lesson — they don't pitch tomorrow",
    ],
    tip: [
      "Test the classroom computer with one team's deck before the bell — fonts often break.",
      "Share the marking rubric with the class for transparency — they should know how they're being judged.",
    ],
  },
  {
    num: 6,
    title: "Pitch Day",
    focus: "STANDING UP · SPEAKING UP · SELLING THE DREAM",
    stages: "9b\nLive Pitches",
    timing: [
      ["0–5 min", "Set up the room as \"App Den\" — investors at the front, podium / front of class for pitchers."],
      ["5–10 min", "5-min final-rehearsal whisper window — teams in corners, last cue-card review."],
      ["10–45 min", "6 pitches × ~5 min pitch + ~1 min Q&A = ~36 mins total. Strict timing — buzzer at 7 mins."],
      ["45–50 min", "Quick public feedback — one WWW per team. Mark sheets completed in private after the lesson."],
    ],
    deliverables: [
      "Time every pitch on phone — write into Criterion 8 box on mark sheet",
      "Note which members spoke and on how many slides",
      "Ask one Q&A question per team — same calibre for all (e.g. \"How does this earn money in year 2?\")",
      "Keep score sheet face-down between pitches — no peer comparison",
    ],
    deliverableHeading: "What you do during pitches:",
    success: [
      "Opens with a story, not a feature list",
      "Eye contact with audience, not the screen",
      "Confident \"I don't know but…\" responses in Q&A",
    ],
    watch: [
      "One member taking over — note for individual contribution adjustment",
      "Teams reading verbatim from cue cards — penalise but don't interrupt",
      "Teams who run out of time and skip closing slide",
    ],
    intervene: [
      "A team is in genuine distress mid-pitch — pause, low-stakes restart from a safe slide",
      "Audience is being unkind — stop the pitch, reset expectations, restart",
    ],
    tip: [
      "Take photos of each team mid-pitch — great for school newsletters / parent comms.",
      "Hand mark sheets back the next lesson with a 60-second whole-class WWW/EBI summary.",
    ],
  },
];

// Build lesson section
const lessonSection = (l) => {
  const heading = l.deliverableHeading || "By end of lesson " + l.num + ", every team must have:";
  return [
    new Paragraph({ pageBreakBefore: true, children: [text("")] }),
    lessonHeader(l.num, l.title, l.focus, l.stages),
    new Paragraph({ spacing: { before: 160 }, children: [text("")] }),
    timing(l.timing),
    new Paragraph({ spacing: { before: 160 }, children: [text("")] }),
    deliverables(heading, l.deliverables),
    new Paragraph({ spacing: { before: 160 }, children: [text("")] }),
    panelGrid(l.success, l.watch, l.intervene, l.tip),
  ];
};

// =======================================================
// END NOTES
// =======================================================
const endNotes = [
  new Paragraph({ pageBreakBefore: true, children: [text("")] }),
  new Paragraph({
    spacing: { before: 240, after: 120 },
    children: [text("END-OF-PROJECT FOLLOW-UPS", { bold: true, size: 22, color: PURPLE })],
    border: { bottom: { style: BorderStyle.SINGLE, size: 18, color: GOLD } },
  }),
  new Paragraph({ spacing: { before: 200 }, children: [text("")] }),
  new Table({
    width: { size: CONTENT_W, type: WidthType.DXA },
    columnWidths: [CONTENT_W],
    rows: [new TableRow({
      children: [new TableCell({
        borders: allBorders(8, PURPLE),
        shading: { fill: PURPLE, type: ShadingType.CLEAR },
        width: { size: CONTENT_W, type: WidthType.DXA },
        margins: { top: 240, bottom: 240, left: 280, right: 280 },
        children: [
          ...[
            ["Showcase:", "Best pitch deck on classroom display + share with department"],
            ["Reflection:", "5-min written reflection next lesson — \"what would you change about your app idea now?\""],
            ["Skills logged:", "Tag this project against speaking, teamwork, design, presenting in your tracker"],
            ["Re-runnable:", "Same brief works for Year 9 with simplified workbook, or A-Level with added technical specs"],
          ].map(([head, body]) => new Paragraph({
            spacing: { before: 100, after: 100 },
            children: [
              text(head + " ", { bold: true, size: 20, color: GOLD }),
              text(body, { size: 20, color: "FFFFFF" }),
            ],
          })),
        ],
      })],
    })],
  }),
];

// =======================================================
// HEADER & FOOTER
// =======================================================
const header = new Header({
  children: [
    new Paragraph({
      tabStops: [
        { type: TabStopType.RIGHT, position: CONTENT_W },
      ],
      children: [
        text("APP DEN · TEACHER PACING GUIDE", { bold: true, size: 16, color: PURPLE }),
        text("\t" + SCHOOL + " · 🔒 PRIVATE", { size: 16, color: RED }),
      ],
      border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: PURPLE, space: 4 } },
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
        text(" — App Den Teacher Pacing Guide · Year 10 · 6 × 50 min", { size: 16, color: MUTED }),
      ],
    }),
  ],
});

// =======================================================
// DOCUMENT
// =======================================================
const doc = new Document({
  creator: "App Den",
  title: "App Den — Teacher Pacing Guide",
  description: "Private teacher lesson-by-lesson plan for the Year 10 App Den project",
  styles: {
    default: { document: { run: { font: "Arial", size: 22 } } },
    paragraphStyles: [
      {
        id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, bold: true, font: "Arial", color: PURPLE },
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
      ...lessons.flatMap(lessonSection),
      ...endNotes,
    ],
  }],
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(OUT, buf);
  console.log(`Saved: ${OUT}`);
  console.log(`Size: ${(buf.length / 1024).toFixed(1)} KB`);
});
