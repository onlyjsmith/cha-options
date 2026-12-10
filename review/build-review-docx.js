// Builds a Word review pack of every statement on the Year 9 options guide, for school sign-off.
// Route map stations, goals, sample timetables and sources (SRC, ST, GOALS, SAMPLE) are read straight from
// index.html. Everything else is copied by hand from the page and must be updated here when the page changes:
// the overview, the routes table, the builder option lists (section 6), the builder messages in renderA/renderF
// and the map hints in specsA/specsF (section 7), contacts, questions, site remarks and the footer.
//
// Usage:  cd review && npm install && npm run build
// Writes review/cha-options-content-review.docx (or the path given as the first argument).
const fs = require("fs");
const path = require("path");
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, ShadingType,
  HeadingLevel, AlignmentType, LevelFormat, BorderStyle, Footer, Header, PageNumber, PageBreak,
  TableOfContents,
} = require("docx");

const SRC_HTML = path.join(__dirname, "..", "index.html");
const OUT = process.argv[2] || path.join(__dirname, "cha-options-content-review.docx");
const html = fs.readFileSync(SRC_HTML, "utf8");

// ---- pull data objects out of the page ----
function grab(name, endMarker) {
  const start = html.indexOf(`const ${name}=`);
  if (start < 0) throw new Error("missing " + name);
  const end = html.indexOf(endMarker, start);
  return html.slice(start + `const ${name}=`.length, end + endMarker.length - 1);
}
const evalObj = (s) => Function(`"use strict";return (${s});`)();
const SRC = evalObj(grab("SRC", "\n};"));
const ST = evalObj(grab("ST", "\n};"));
const GOALS = evalObj(grab("GOALS", "\n];"));
const SAMPLE = evalObj(grab("SAMPLE", "\n};"));

// ---- text helpers: turn site HTML (<b>, entities) into runs ----
const decode = (s) => s.replace(/&amp;/g, "&").replace(/&lt;/g, "<").replace(/&gt;/g, ">").replace(/&quot;/g, '"').replace(/&nbsp;/g, " ");
const FONT = "Arial";
function runs(text, opts = {}) {
  const out = [];
  const parts = String(text).split(/(<b>.*?<\/b>)/g);
  for (const p of parts) {
    if (!p) continue;
    const m = p.match(/^<b>(.*)<\/b>$/);
    const t = decode((m ? m[1] : p).replace(/<[^>]+>/g, ""));
    out.push(new TextRun({ text: t, bold: !!m || opts.bold, italics: opts.italics, size: opts.size, color: opts.color, font: FONT }));
  }
  return out;
}
const P = (text, opts = {}) => new Paragraph({ children: runs(text, opts), spacing: { after: opts.after ?? 120 }, ...(opts.para || {}) });
const H1 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_1, children: [new TextRun({ text: t, font: FONT })] });
const H2 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_2, children: [new TextRun({ text: t, font: FONT })] });
const H3 = (t) => new Paragraph({ heading: HeadingLevel.HEADING_3, children: [new TextRun({ text: t, font: FONT })] });
const bullet = (text) => new Paragraph({ numbering: { reference: "bul", level: 0 }, children: runs(text), spacing: { after: 60 } });
const srcText = (keys) => (keys && keys.length ? "Source: " + keys.map((k) => SRC[k][0]).join("; ") : "");

// ---- review table: Ref | Statement | OK? | Comment ----
const W = [900, 5600, 700, 2426]; // A4 with 1in margins = 9026 dxa... we use 0.8in margins below
const TOTAL = W.reduce((a, b) => a + b, 0);
const border = { style: BorderStyle.SINGLE, size: 4, color: "BFC5CC" };
const borders = { top: border, bottom: border, left: border, right: border };
const cell = (children, w, shade) =>
  new TableCell({
    width: { size: w, type: WidthType.DXA },
    borders,
    shading: shade ? { fill: shade, type: ShadingType.CLEAR, color: "auto" } : undefined,
    margins: { top: 60, bottom: 60, left: 100, right: 100 },
    children: Array.isArray(children) ? children : [children],
  });
const headRow = () =>
  new TableRow({
    tableHeader: true,
    children: ["Ref", "Statement on the site", "OK?", "Reviewer comment / correction"].map((t, i) =>
      cell(new Paragraph({ children: [new TextRun({ text: t, bold: true, size: 18, font: FONT })] }), W[i], "E8ECF1")
    ),
  });
let refCount = 0;
function reviewTable(prefix, items) {
  // items: [{text, sub?}] ; text may contain <b>
  const rows = [headRow()];
  items.forEach((it, i) => {
    const ref = `${prefix}.${i + 1}`;
    refCount++;
    const body = [new Paragraph({ children: runs(it.label ? `<b>${it.label}</b> ` + it.text : it.text, { size: 20 }), spacing: { after: it.sub ? 40 : 0 } })];
    if (it.sub) body.push(new Paragraph({ children: runs(it.sub, { size: 16, color: "5B6573", italics: true }) }));
    rows.push(
      new TableRow({
        cantSplit: true,
        children: [
          cell(new Paragraph({ children: [new TextRun({ text: ref, size: 18, color: "5B6573", font: FONT })] }), W[0]),
          cell(body, W[1]),
          cell(new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "☐", size: 24, font: FONT })] }), W[2]),
          cell(new Paragraph({ children: [] }), W[3]),
        ],
      })
    );
  });
  return new Table({ width: { size: TOTAL, type: WidthType.DXA }, columnWidths: W, rows });
}
const gap = () => new Paragraph({ children: [], spacing: { after: 120 } });

// ---- content ----
const doc = [];

// Cover
doc.push(new Paragraph({ heading: HeadingLevel.TITLE, children: [new TextRun({ text: "Year 9 Options Guide: content review", font: FONT })] }));
doc.push(P("La Châtaigneraie, Year 9 options for 2027–29", { size: 26, color: "5B6573", after: 360 }));
doc.push(P("<b>What this is.</b> A parent has built an unofficial one-page guide to the Year 9 options, drawn from the school's own options site and the documents linked from it. Before sharing it with other families, we would like someone at the school to confirm that its facts, conclusions and advice are correct."));
doc.push(P("<b>What this document contains.</b> Every factual statement, conclusion and piece of advice on the guide, in English, grouped by the guide's sections. The interactive parts (the route map, the goal buttons and the timetable builder) are written out in full, including every message the timetable builder can show and the condition that triggers it. Layout, colours and the French translation are not included; the French version is a translation of the same content."));
doc.push(P("<b>How to review.</b> For each numbered row, tick <b>OK?</b> if it is correct, or write a correction or comment in the last column. Section 9 lists questions the published documents don't answer; answers there would let us fill the gaps. The sign-off block is at the end."));
doc.push(P("<b>What will appear on the guide.</b> The guide says clearly that it is an unofficial parent summary, not a school publication, and links to the school's original site. The page uses no cookies, analytics or tracking."));
doc.push(gap());
doc.push(new Table({
  width: { size: TOTAL, type: WidthType.DXA }, columnWidths: [2600, TOTAL - 2600],
  rows: [
    ["Content compiled", "10 December 2026"],
    ["Sources used", "Anglophone Y10–11 brochure, Maturité brochure, Tertiary Guidance Booklet, Y9 and Y11 guidance FAQs and slides, IB options brochure 2027–29, subject FAQs (Maths, Science, Modern Languages, English, Anglais, Computer courses, Music, History, Geography, OS Économie-Droit). Promotional videos were not reviewed."],
    ["Original site", "sites.google.com/ecolint.ch/cha-sec-options"],
    ["Prepared by", "Jonathan Smith (parent)"],
  ].map(([a, b]) => new TableRow({ children: [cell(P(`<b>${a}</b>`, { size: 20, after: 0 }), 2600, "F4F6F8"), cell(P(b, { size: 20, after: 0 }), TOTAL - 2600)] })),
}));
doc.push(new Paragraph({ children: [new PageBreak()] }));
doc.push(new TableOfContents("Contents", { hyperlink: true, headingStyleRange: "1-1" }));
doc.push(new Paragraph({ children: [new PageBreak()] }));

// 1. Headline conclusions
doc.push(H1("1. Headline conclusions"));
doc.push(P("The three statements shown at the top of the guide's first page. Everything else builds on these."));
doc.push(reviewTable("1", [
  { label: "One big decision in Year 9.", text: "Which route: anglophone (IGCSE then IB) or francophone (Swiss Maturité). It sets the main teaching language and the qualification for Years 10 to 13." },
  { label: "A few small choices.", text: "Anglophone: science load, one humanity, one arts/tech slot, one free slot. Francophone: Standard or Bilingual, German or Italian, Art or Music." },
  { label: "Most doors stay open.", text: "The school's own guidance: \"the curriculum choices made in Year 9 do not significantly affect choices made later\". The choices that really shape things come in Years 10 and 11." },
]));

// 2. Routes compared
doc.push(H1("2. The two routes compared"));
doc.push(P("A side-by-side table on the guide's first page. Each row is shown here as two statements."));
const cmp = [
  ["Main language", "English, plus French class and optionally a humanity in French", "French (70/30 French/English if Bilingual), plus English class"],
  ["Years 10–11", "IGCSE courses, most with optional external exams (typically 7–8 subjects)", "Maturité curriculum; IGCSE exams possible in English, German or Italian"],
  ["Years 12–13", "IB Diploma (6 subjects, 3 HL + 3 SL, plus TOK/EE/CAS) or IB Courses; IBCP at Nations campus", "Swiss Maturité, exams in two parts (end of Y12 and end of Y13, August–September in Lausanne)"],
  ["Swiss universities", "Accepted only if IB subject/level/points rules are met (rules can change each January). IB Arts and Music are not accepted.", "Guaranteed access to all Swiss universities, EPFL/ETH included (medicine has extra residency/permit rules)"],
  ["Elsewhere", "Accepted everywhere. IGCSE grades help in UK, Canada and US applications.", "Accepted everywhere, but late results mean a gap year for some systems (all German and Irish public universities; many in the US and Canada; possibly NL and UK). UK offers are a little higher than for IB."],
  ["Class size", "Max 24, min 10 for a course to run", "Average about 17"],
];
doc.push(reviewTable("2", cmp.flatMap(([k, a, f]) => [{ label: `${k}, anglophone:`, text: a }, { label: `${k}, francophone:`, text: f }])));
doc.push(P("Source: Tertiary Guidance Booklet pp. 5, 9, 27; Y9 Guidance FAQ; Maturité brochure; Anglophone brochure.", { size: 16, color: "5B6573", italics: true, para: { spacing: { before: 80, after: 120 } } }));

// 3. Route map stations
doc.push(H1("3. Route map: what is decided each year"));
doc.push(P("The route map shows the two routes as lines from Year 9 to after school. Selecting a station shows the panel below. Panel headings on the site: \"You choose\", \"The school decides\", \"Stays open\", \"Good to know\" and \"Ask the school\"."));
const ORDER = [["y9", "3.1"], ["a10", "3.2"], ["a11", "3.3"], ["a12", "3.4"], ["a13", "3.5"], ["f10", "3.6"], ["f11", "3.7"], ["f12", "3.8"], ["f13", "3.9"], ["after", "3.10"], ["switch", "3.11"]];
const LBL = { you: "You choose:", school: "The school decides:", open: "Stays open:", note: "Good to know:", ask: "Ask the school:" };
for (const [id, ref] of ORDER) {
  const s = ST[id];
  doc.push(H2(`${ref} ${s.title}`));
  const items = [{ label: "When:", text: s.when }];
  for (const k of ["you", "school", "open", "note", "ask"]) (s[k] || []).forEach((t) => items.push({ label: LBL[k], text: t }));
  doc.push(reviewTable(ref, items));
  doc.push(P(srcText(s.src), { size: 16, color: "5B6573", italics: true, para: { spacing: { before: 80, after: 160 } } }));
}

// 4. Goals
doc.push(H1("4. Advice by goal"));
doc.push(P("Families pick what matters most to them from a row of buttons. The guide's introduction to this section reads: \"The school's guidance says to choose by interest and strength first. Where a destination or subject area does change the advice, it is listed here. The map above highlights the route that suits it.\""));
doc.push(P("Each goal shows a headline and advice points, then loads a sample Year 10–11 timetable (section 5). Where a goal leans towards one route, the route map highlights that route; this is noted as \"Route shown first\"."));
GOALS.forEach((g, i) => {
  const ref = `4.${i + 1}`;
  doc.push(H2(`${ref} ${g.label}`));
  const items = [{ label: "Headline:", text: g.head }];
  if (g.lean) items.push({ label: "Route shown first:", text: g.lean > 0 ? "Francophone (Maturité)" : "Anglophone (IGCSE → IB)" });
  g.pts.forEach((t) => items.push({ text: t }));
  doc.push(reviewTable(ref, items));
  doc.push(P(srcText(g.src), { size: 16, color: "5B6573", italics: true, para: { spacing: { before: 80, after: 160 } } }));
});

// 5. Sample timetables
doc.push(H1("5. Sample timetables for each goal"));
doc.push(P("<b>Important context:</b> these sample timetables are the guide author's own examples, built from the advice above. They are not published by the school, and the guide says so. Families can change every choice. The guide adds: \"Slots not mentioned above are placeholders: choose what your child enjoys.\""));
const A_NAMES = {
  sci: { double: "Double Science", triple: "Triple Science", single: "Single Science + support" },
  hum: { geo: "Geography", hist: "History" }, humlang: { en: "in English", fr: "in French" },
  slot: { ddd: "Digital Design & Development", va: "Visual Arts", music: "Music", theatre: "Theatre", vid: "Video & Animation", pe: "Extra PE", german: "German", spanish: "Spanish", mt: "Mother tongue" },
};
const anglo = (a) => {
  const va = a.va === "pathway" ? "Visual Arts Pathway" : "IGCSE Art & Design";
  const nm = (k) => (k === "va" ? va : A_NAMES.slot[k]);
  const other = a.hum === "geo" ? "History" : "Geography";
  const free = a.sci === "triple" ? "taken by Triple Science" : a.free === "other-hum" ? `${other} (second humanity)` : nm(a.free);
  return `${A_NAMES.sci[a.sci]} · ${A_NAMES.hum[a.hum]} ${A_NAMES.humlang[a.humlang]} · Activity & Creativity: ${nm(a.ac)} · Free slot: ${free}`;
};
const franco = (f) => `${f.mtype === "bil" ? "Bilingual" : "Standard"} Maturité · ${f.l3 === "de" ? "German" : "Italian"} · ${f.art === "va" ? "Visual Arts" : "Music"}`;
const sampleTbl = [headRow()];
const SW = W;
GOALS.forEach((g, i) => {
  const s = SAMPLE[g.id];
  const ref = `5.${i + 1}`;
  refCount++;
  sampleTbl.push(new TableRow({
    cantSplit: true,
    children: [
      cell(P(ref, { size: 18, color: "5B6573", after: 0 }), SW[0]),
      cell([
        P(`<b>${g.label}.</b> ${s.why}`, { size: 20, after: 60 }),
        P(`<b>Anglophone:</b> ${anglo(s.a)}`, { size: 18, after: 40 }),
        P(`<b>Francophone:</b> ${franco(s.f)}`, { size: 18, after: 0 }),
      ], SW[1]),
      cell(new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "☐", size: 24, font: FONT })] }), SW[2]),
      cell(new Paragraph({ children: [] }), SW[3]),
    ],
  }));
});
doc.push(new Table({ width: { size: TOTAL, type: WidthType.DXA }, columnWidths: W, rows: sampleTbl }));
doc.push(P("Maths tier is set to Higher in every anglophone sample; the English class on the francophone side is set to \"6 or above\".", { size: 16, color: "5B6573", italics: true, para: { spacing: { before: 80, after: 160 } } }));

// 6. Timetable builder – fixed facts and options
doc.push(H1("6. Timetable builder: subjects and options"));
doc.push(P("Below the sample, families can change any choice. These are the fixed facts and option lists the builder uses."));
doc.push(H2("6.1 Anglophone"));
doc.push(reviewTable("6.1", [
  { label: "Everyone takes:", text: "English (language + literature), French, Maths, Global Issues, core PE (1.5 h/week)." },
  { label: "Science:", text: "counts as 2 slots, or 3 for Triple. Options: Double award · Triple award · Single + support (by invitation)." },
  { label: "Humanity (1 slot):", text: "Geography or History, taught in English or taught in French." },
  { label: "Activity & Creativity (1 slot):", text: "Digital Design & Development · Visual Arts (IGCSE Art & Design, or Visual Arts Pathway with no exam) · Music · Theatre · Video & Animation · Extra PE." },
  { label: "Free choice (1 slot):", text: "Second humanity · German · Spanish · Mother tongue (private, paid) · or any Activity & Creativity subject not already taken. Triple Science uses this slot." },
  { label: "Placed by teachers (you discuss, they recommend):", text: "Maths: Higher, Further or Foundation." },
  { label: "IGCSE count:", text: "English lang + lit = 2 IGCSEs; French, Maths = 1 each (Further Maths = 2); Global Issues and core PE = no IGCSE; Double Science = 2, Triple = 3, Single = 1; humanity in English = IGCSE, in French = no IGCSE; Extra PE, IGCSE Art & Design, German, Spanish, second humanity = IGCSE; Digital Design & Development, Visual Arts Pathway, Music, Theatre, Video & Animation = no IGCSE; Mother tongue = varies." },
]));
doc.push(gap());
doc.push(H2("6.2 Francophone"));
doc.push(reviewTable("6.2", [
  { label: "Everyone takes (Year 10):", text: "French, English (IGCSE), Maths, Biology, Chemistry, Physics, History, Geography, PE, an introduction to Economics, IT. Average class size is about 17." },
  { label: "Type of Maturité:", text: "Standard (all in French) or Bilingual (History + Geography in English, earns a bilingual certificate)." },
  { label: "Second national language:", text: "German or Italian. IGCSE option in Year 11." },
  { label: "Arts subject:", text: "Visual Arts or Music. No IGCSE." },
  { label: "English class, set by the English average at the end of Year 9:", text: "6 or above → English First Language; 5.5 → First or Second Language, decided by the school; 5 or below → English as a Second Language. IGCSE option in Year 11." },
  { label: "Chosen later, in Year 10:", text: "Specific Option (OS): Biochemistry (→ science, medicine), Economics & Law (→ economics, law), Visual Arts (→ arts). Coefficient 3: Maths (→ maths, sciences, computer science), English, or German/Italian." },
]));

// 7. Builder messages
doc.push(new Paragraph({ children: [new PageBreak()] }));
doc.push(H1("7. Timetable builder: advice shown for each choice"));
doc.push(P("As families change choices, the builder shows a board titled \"Where this leads\" (destinations marked Open, Check, Limited, Delayed or Closed) and a list of \"Good to know\" notes. Each row below is one message, with the choice that triggers it."));
doc.push(H2("7.1 Anglophone messages"));
const NA = [
  ["Double Science", "<b>Double Science</b> keeps every IB science open at HL, and is the route most students take, including future medics and engineers.", "IB sciences at Higher Level: OPEN"],
  ["Triple Science", "<b>Triple Science</b> takes 9 hours a week and uses up the free slot. It is a strong base if they love science, but it is not required for any IB subject or degree.", "IB sciences at Higher Level: OPEN"],
  ["Single Science", "<b>Single Science</b> leads to IB <b>SL</b> sciences only. HL science is closed. It is offered only on the Science department's recommendation.", "IB sciences at Higher Level: CLOSED"],
  ["Humanity in French", "<b>[Geography/History] in French</b> is taught with a Maturité class for 2 hours a week, with no IGCSE. IB [Geography/History] is still open, but the English course is better practice for IB essays and source work. It builds French for French-speaking universities. It may not be available with every combination.", "IB Geography/History: OPEN"],
  ["Humanity in English", "<b>[Geography/History] in English</b> is an IGCSE course, 3 hours a week. IB Geography or History both stay open, and you can switch between them at IB.", "IB Geography or History: OPEN"],
  ["History as the humanity", "<b>History</b> is the humanity the counsellors suggest for US state universities that require it.", "US universities that want History: OPEN"],
  ["Second humanity in the free slot", "<b>Both humanities</b> are a strong combination for law, politics, IR and US applications (some US state universities require History).", "US universities that want History: OPEN"],
  ["Geography, and no History anywhere", "For US state universities that require History, the counsellors suggest History as the humanity.", "US universities that want History: CHECK"],
  ["German or Spanish in the free slot", "<b>[German/Spanish]</b> keeps Language B open at IB, possibly with an early SL exam at the end of Year 12. These are continuation courses (3+ years of study), not for beginners.", "IB German/Spanish (Language B): OPEN"],
  ["Studied German or Spanish in Years 7–9, and not continuing it", "<b>Dropping German or Spanish:</b> they won't be allowed to restart it as an IB beginner (ab initio). They could rejoin later in a Language B class with students who have studied it for five years.", "IB German or Spanish as a beginner: CLOSED"],
  ["Mother tongue in the free slot", "<b>Mother tongue</b> lessons can sit in the timetable, but they are private and paid. Contact the Head of Languages.", ""],
  ["Digital Design & Development", "<b>Digital Design & Development</b> is the counsellors' pick for future computer science. It is project-based with no exam, and no coding experience is needed.", ""],
  ["Extra PE", "<b>Extra PE</b> turns PE into a full IGCSE course (theory exam + practical coursework).", ""],
  ["Music", "<b>Music</b>: no prior theory needed. It is good preparation for IB Music, but IB Music is not accepted by Swiss universities.", ""],
  ["IGCSE Art & Design", "<b>IGCSE Art & Design</b> is externally assessed and recognised internationally.", ""],
  ["Visual Arts Pathway", "<b>Visual Arts Pathway</b> is a school-designed course with exhibitions and a portfolio, assessed internally with no external exam. It leads directly into IB Visual Arts.", ""],
  ["Foundation maths", "<b>Foundation maths</b> caps the IGCSE grade at 5 and normally leads to IB SL Maths AI only. Teachers recommend this tier.", "IB Maths at any level: LIMITED"],
  ["Further maths", "<b>Further Maths</b> needs a teacher recommendation and an end-of-Year-9 test. It adds an IGCSE and workload. It is not needed for IB HL Maths, and students can drop back to Higher with nothing lost.", "IB Maths at any level: OPEN"],
  ["Higher maths", "<b>Higher maths</b> keeps every IB maths course and level open.", "IB Maths at any level: OPEN"],
  ["Always shown", "Swiss universities accept the IB Diploma only if their IB subject, level and points rules are met, and the rules can change each January. IB Arts and Music are not accepted.", "Swiss universities: CHECK"],
  ["Route map hint", "History is the humanity counsellors suggest for US state universities that require it.", ""],
  ["Route map hint", "Digital Design & Development is the counsellors' pick for computer science.", ""],
  ["Route map hint", "Music is fine now, but IB Music (chosen later) isn't accepted by Swiss universities.", ""],
  ["Route map label, Triple Science + continuing a language", "No room: Triple Science uses the free slot this language needs.", "IB Language B: CLOSED"],
];
const toItems = (arr) => arr.map(([when, text, board]) => ({ label: `When: ${when}.`, text, sub: board ? `Board: ${board}` : "" }));
doc.push(reviewTable("7.1", toItems(NA)));
doc.push(P(srcText(["ybro", "faq9", "pres9", "sci", "maths", "lang", "cs", "guide"]), { size: 16, color: "5B6573", italics: true, para: { spacing: { before: 80, after: 160 } } }));
doc.push(H2("7.2 Francophone messages"));
const NF = [
  ["Always shown", "The Maturité gives guaranteed access to all Swiss universities, EPFL and ETH included. Medicine has extra residency and permit rules.", "Swiss universities, EPFL & ETH: OPEN"],
  ["Bilingual Maturité", "<b>Bilingual</b> means History and Geography in English, and the final Philosophy oral in English. Students earn a bilingual certificate and stronger English for English-speaking universities.", "English-speaking universities: OPEN"],
  ["Standard Maturité", "<b>Standard</b> means everything except English and the third language is taught in French.", ""],
  ["German", "<b>German</b> is spoken in 65% of Switzerland. It is needed for German-speaking Swiss universities and Swiss veterinary medicine, and useful for Germany.", "German-speaking Swiss universities: OPEN"],
  ["Italian", "<b>Italian</b> is useful for Ticino and Italian universities. Check German isn't needed for any likely destination.", "German-speaking Swiss universities: CHECK"],
  ["Visual Arts", "<b>Visual Arts</b> is the one to choose for a History of Art degree. It also leads to the Visual Arts OS later.", ""],
  ["Music", "<b>Music</b> is the one to choose for a Music degree. Plan to rent or buy an instrument and pay for private lessons.", ""],
  ["English average 5 or below", "At an English average of 5 or below, the class is English as a Second Language. Anyone aiming for an English-speaking university will need B2 English, so keep it a priority.", "English-speaking universities: CHECK"],
  ["Always shown", "Final results come in August–September of Year 13. That means a gap year for German and Irish public universities and many US and Canadian ones.", "German & Irish public universities: DELAYED"],
  ["Route map hint", "Germany requires coefficient-3 Maths plus OS Biochemistry for science, engineering and medicine.", ""],
  ["Route map hint", "Bilingual means History and Geography in English. Who can take it isn't published: ask the school.", ""],
];
doc.push(reviewTable("7.2", toItems(NF)));
doc.push(P(srcText(["matu", "anglais", "guide", "faq9"]), { size: 16, color: "5B6573", italics: true, para: { spacing: { before: 80, after: 160 } } }));

// 8. Contacts
doc.push(H1("8. Who to contact"));
doc.push(P("Please check names, roles and addresses are current and that the school is happy for them to appear on a parent-made page."));
doc.push(reviewTable("8", [
  { label: "Thomas Hetherington", text: "Asst. Principal Y10–11: options, changes, arts exemptions · thomas.hetherington@ecolint.ch" },
  { label: "Aurélie Darré", text: "Maturité coordinator · aurelie.darre@ecolint.ch" },
  { label: "Ben Colliard", text: "Guidance coordinator; UK, IE, NL, DE, ES, Asia, AU · ben.colliard@ecolint.ch" },
  { label: "Krista Jacobson", text: "US, Canada, UK, NL, DE, IT, Nordics · krista.jacobson@ecolint.ch (the Maturité brochure gives krista.despotovic-jacobson@ecolint.ch)" },
  { label: "Thaïs Ruegg", text: "Switzerland, France, Belgium, IT, ES · thais.ruegg@ecolint.ch" },
  { label: "David Wynne-Jones", text: "UK, Ireland, medicine (UK & Europe), Denmark · david.wynne-jones@ecolint.ch" },
  { label: "Heads of department", text: "Science · Maths · Languages · Humanities: timothy.bowker@ · frederic.lalaz@ · richard.bourlet@ · lucinda.gould@ (ecolint.ch)" },
  { label: "Office hours:", text: "Counsellors keep office hours at break and lunch (Alp 1.17–1.21)." },
]));

// 9. Open questions
doc.push(H1("9. Questions the published documents don't answer"));
doc.push(P("The guide lists these as \"Questions to ask the school\". If you can answer any of them, the guide can state the answer instead."));
const Q = [
  ["When is the Year 9 options form due?", "The Year 11 process has a date (3 Feb 2027). No Year 9 date is published. The route map currently says \"January–February 2027 (exact form date not published)\"."],
  ["Can a student switch routes later?", "For example Maturité to IB at Year 12, or IB to Maturité. Nothing on the site says yes or no. This is the main thing that would make the Year 9 choice reversible."],
  ["Who can take the Bilingual Maturité?", "Is there an English-level requirement?"],
  ["Can a beginner start German or Italian on the Maturité route?", ""],
  ["Which combinations block a humanity taught in French?", "The brochure says this option is \"not always available\", depending on other choices."],
  ["When is the Further Maths test at the end of Year 9?", ""],
];
const QW = [900, 4300, TOTAL - 900 - 4300];
const qRows = [new TableRow({ tableHeader: true, children: ["Ref", "Question", "Answer from the school"].map((t, i) => cell(P(`<b>${t}</b>`, { size: 18, after: 0 }), QW[i], "E8ECF1")) })];
Q.forEach(([q, ctx], i) => {
  refCount++;
  qRows.push(new TableRow({ cantSplit: true, children: [
    cell(P(`9.${i + 1}`, { size: 18, color: "5B6573", after: 0 }), QW[0]),
    cell([P(`<b>${q}</b>`, { size: 20, after: ctx ? 40 : 0 }), ...(ctx ? [P(ctx, { size: 18, color: "5B6573", after: 0 })] : [])], QW[1]),
    cell(new Paragraph({ children: [] }), QW[2]),
  ] }));
});
doc.push(new Table({ width: { size: TOTAL, type: WidthType.DXA }, columnWidths: QW, rows: qRows }));

// 10. Remarks about the original site
doc.push(H1("10. Remarks about the school's options site"));
doc.push(P("The guide includes a short section titled \"Why the original site is hard to use\". It is included here so the school can check it is accurate and fair, or ask for it to be changed or removed."));
doc.push(reviewTable("10", [
  { text: "Each subject has its own page holding one embedded document, so there are 55 pages and about 60 files. The two documents that matter most, the guidance booklet and the brochures, are not on the Year 9 landing page." },
  { text: "The site uses one name for two different things. The anglophone \"Computer Science\" page actually describes <b>Digital Design & Development</b> and <b>Video (Film) & Animation</b>. Neither has an IGCSE exam. IB Computer Science is a separate Year 12 subject." },
  { text: "Some documents are out of date or contradict each other. The anglophone brochure says \"Issued December 2026\" on its cover and \"December 2025\" in its contents. The English FAQ is titled 2023 and the PE brochure 2023/24. The French-language IB brochure is still addressed to the class of 2028. The IB brochure's IBCP section refers to students \"entering Year 12 in September 2025\"." },
  { text: "The Theatre page is only a video, with no written course description." },
]));

// 11. Footer
doc.push(H1("11. Disclaimer and privacy wording"));
doc.push(reviewTable("11", [
  { text: "Unofficial parent summary, compiled 10 December 2026 from the La Châtaigneraie 2026/27 options site and the documents linked from it: the Y10–11 brochures, the Maturité brochure, the Tertiary Guidance Booklet, the Y9 and Y11 guidance FAQs and slides, the IB options brochure, and the subject FAQs. Promotional videos were not reviewed." },
  { text: "<b>Privacy.</b> This page uses no cookies, no analytics and no tracking, and it stores nothing on your device. It loads nothing from other sites. Your choices exist only in the page address, which changes as you click; nothing is sent anywhere. Copy link just copies that address. Like any website, the host keeps standard server logs." },
  { label: "Would the school like any wording added?", text: "For example a line such as \"Reviewed by La Châtaigneraie on [date]\", or a statement that the school's own documents take precedence." },
]));

// Sign-off
doc.push(new Paragraph({ children: [new PageBreak()] }));
doc.push(H1("Sign-off"));
doc.push(P("I have reviewed the content in this document. (Tick one.)"));
["Approved as written.", "Approved, subject to the corrections marked in this document.", "Not approved. Comments are marked in this document."].forEach((t) =>
  doc.push(new Paragraph({ children: [new TextRun({ text: "☐  ", size: 26, font: FONT }), ...runs(t)], spacing: { after: 120 } }))
);
doc.push(gap());
const SG = [2600, TOTAL - 2600];
doc.push(new Table({
  width: { size: TOTAL, type: WidthType.DXA }, columnWidths: SG,
  rows: ["Name", "Role", "Signature", "Date", "May the guide say it was reviewed by the school?  Yes / No"].map((t) => new TableRow({
    height: { value: 700, rule: "atLeast" },
    children: [cell(P(`<b>${t.split("  ")[0]}</b>`, { size: 20, after: 0 }), SG[0], "F4F6F8"), cell(P(t.includes("  ") ? t.split("  ")[1] : "", { size: 20, after: 0 }), SG[1])],
  })),
}));
doc.push(gap());
doc.push(P("Please return this document to Jonathan Smith. Thank you for your time.", { color: "5B6573" }));

// ---- assemble ----
const document = new Document({
  creator: "Jonathan Smith",
  title: "Year 9 Options Guide: content review",
  styles: {
    default: { document: { run: { font: FONT, size: 21 } } },
    paragraphStyles: [
      { id: "Title", name: "Title", basedOn: "Normal", run: { font: FONT, size: 44, bold: true, color: "1F2A37" }, paragraph: { spacing: { before: 1800, after: 120 } } },
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 30, bold: true, color: "1F2A37" }, paragraph: { spacing: { before: 360, after: 140 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 24, bold: true, color: "2F6FB0" }, paragraph: { spacing: { before: 240, after: 100 }, keepNext: true, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true, run: { font: FONT, size: 22, bold: true }, paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, outlineLevel: 2 } },
    ],
  },
  numbering: { config: [{ reference: "bul", levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } } } }] }] },
  features: { updateFields: true },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1134, left: 1134, right: 1134 } } },
    headers: { default: new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ text: "Year 9 Options Guide: content review · DRAFT for school sign-off", size: 16, color: "8A94A3", font: FONT })] })] }) },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: ["Page ", PageNumber.CURRENT, " of ", PageNumber.TOTAL_PAGES], size: 16, color: "8A94A3", font: FONT })] })] }) },
    children: doc,
  }],
});
Packer.toBuffer(document).then((buf) => { fs.writeFileSync(OUT, buf);
  require("child_process").spawnSync("zip", ["-qd", OUT, "*/"]); // drop folder entries; Word can refuse them
  console.log("wrote", OUT, "statements:", refCount); });
