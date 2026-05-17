// Fidelity Consulting — Brief za izradu web sajta
// Generates a polished Word document on A4 with full brand brief

const fs = require('fs');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  Header, Footer, AlignmentType, PageOrientation, LevelFormat,
  HeadingLevel, BorderStyle, WidthType, ShadingType,
  PageNumber, PageBreak, TabStopType, TabStopPosition
} = require('docx');

// ============ TOKENS ============
const NAVY = "0A1F3D";
const GOLD = "C9A961";
const GRAPHITE = "1A2332";
const MUTED = "6B7385";
const BORDER = "E8EAEE";
const OFFWHITE = "F7F8FA";

const border = (color = BORDER) => ({ style: BorderStyle.SINGLE, size: 4, color });
const borders = (color = BORDER) => ({
  top: border(color), bottom: border(color), left: border(color), right: border(color)
});

// ============ HELPERS ============
const p = (text, opts = {}) => new Paragraph({
  spacing: { after: 160, line: 320, ...opts.spacing },
  alignment: opts.alignment,
  children: [new TextRun({ text, font: "Calibri", size: 22, color: GRAPHITE, ...opts.run })]
});

const lead = (text) => new Paragraph({
  spacing: { after: 280, line: 340 },
  children: [new TextRun({ text, font: "Calibri", size: 24, color: GRAPHITE, italics: false })]
});

const muted = (text) => new Paragraph({
  spacing: { after: 160, line: 300 },
  children: [new TextRun({ text, font: "Calibri", size: 20, color: MUTED })]
});

const h1 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_1,
  spacing: { before: 480, after: 240 },
  children: [new TextRun({ text, font: "Georgia", size: 44, bold: false, color: NAVY })]
});

const h2 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_2,
  spacing: { before: 360, after: 180 },
  children: [new TextRun({ text, font: "Georgia", size: 32, bold: false, color: NAVY })]
});

const h3 = (text) => new Paragraph({
  heading: HeadingLevel.HEADING_3,
  spacing: { before: 280, after: 140 },
  children: [new TextRun({ text, font: "Georgia", size: 26, bold: false, color: NAVY })]
});

const h4 = (text) => new Paragraph({
  spacing: { before: 200, after: 100 },
  children: [new TextRun({ text, font: "Calibri", size: 22, bold: true, color: NAVY })]
});

const eyebrow = (text) => new Paragraph({
  spacing: { before: 160, after: 80 },
  children: [new TextRun({ text: text.toUpperCase(), font: "Calibri", size: 16, bold: true, color: GOLD, characterSpacing: 80 })]
});

const bullet = (text) => new Paragraph({
  numbering: { reference: "bullets", level: 0 },
  spacing: { after: 100, line: 300 },
  children: [new TextRun({ text, font: "Calibri", size: 22, color: GRAPHITE })]
});

const numbered = (text) => new Paragraph({
  numbering: { reference: "numbers", level: 0 },
  spacing: { after: 100, line: 300 },
  children: [new TextRun({ text, font: "Calibri", size: 22, color: GRAPHITE })]
});

const quote = (text) => new Paragraph({
  spacing: { before: 240, after: 240, line: 360 },
  indent: { left: 480 },
  border: { left: { style: BorderStyle.SINGLE, size: 18, color: GOLD, space: 12 } },
  children: [new TextRun({ text, font: "Georgia", size: 26, italics: true, color: NAVY })]
});

const divider = () => new Paragraph({
  spacing: { before: 240, after: 240 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: BORDER, space: 1 } },
  children: [new TextRun({ text: "" })]
});

const blank = () => new Paragraph({ children: [new TextRun({ text: "" })], spacing: { after: 120 } });

// Two-column row in a clean table
const kvRow = (key, value, keyWidth = 2400, valWidth = 6960) => new TableRow({
  children: [
    new TableCell({
      borders: borders(),
      width: { size: keyWidth, type: WidthType.DXA },
      margins: { top: 120, bottom: 120, left: 160, right: 160 },
      shading: { fill: OFFWHITE, type: ShadingType.CLEAR },
      children: [new Paragraph({ children: [new TextRun({ text: key, font: "Calibri", size: 20, bold: true, color: NAVY })] })]
    }),
    new TableCell({
      borders: borders(),
      width: { size: valWidth, type: WidthType.DXA },
      margins: { top: 120, bottom: 120, left: 160, right: 160 },
      children: [new Paragraph({ children: [new TextRun({ text: value, font: "Calibri", size: 20, color: GRAPHITE })] })]
    })
  ]
});

const colorRow = (name, hex, usage) => new TableRow({
  children: [
    new TableCell({
      borders: borders(),
      width: { size: 1200, type: WidthType.DXA },
      margins: { top: 200, bottom: 200, left: 80, right: 80 },
      shading: { fill: hex, type: ShadingType.CLEAR },
      children: [new Paragraph({ children: [new TextRun({ text: " ", size: 10 })] })]
    }),
    new TableCell({
      borders: borders(),
      width: { size: 2400, type: WidthType.DXA },
      margins: { top: 120, bottom: 120, left: 160, right: 160 },
      children: [new Paragraph({ children: [new TextRun({ text: name, font: "Calibri", size: 20, bold: true, color: NAVY })] })]
    }),
    new TableCell({
      borders: borders(),
      width: { size: 1800, type: WidthType.DXA },
      margins: { top: 120, bottom: 120, left: 160, right: 160 },
      children: [new Paragraph({ children: [new TextRun({ text: `#${hex}`, font: "Consolas", size: 20, color: GRAPHITE })] })]
    }),
    new TableCell({
      borders: borders(),
      width: { size: 3960, type: WidthType.DXA },
      margins: { top: 120, bottom: 120, left: 160, right: 160 },
      children: [new Paragraph({ children: [new TextRun({ text: usage, font: "Calibri", size: 20, color: MUTED })] })]
    })
  ]
});

const seoRow = (page, title, desc) => new TableRow({
  children: [
    new TableCell({
      borders: borders(),
      width: { size: 1800, type: WidthType.DXA },
      margins: { top: 140, bottom: 140, left: 160, right: 160 },
      shading: { fill: OFFWHITE, type: ShadingType.CLEAR },
      children: [new Paragraph({ children: [new TextRun({ text: page, font: "Calibri", size: 20, bold: true, color: NAVY })] })]
    }),
    new TableCell({
      borders: borders(),
      width: { size: 3300, type: WidthType.DXA },
      margins: { top: 140, bottom: 140, left: 160, right: 160 },
      children: [new Paragraph({ children: [new TextRun({ text: title, font: "Calibri", size: 19, color: GRAPHITE })] })]
    }),
    new TableCell({
      borders: borders(),
      width: { size: 4260, type: WidthType.DXA },
      margins: { top: 140, bottom: 140, left: 160, right: 160 },
      children: [new Paragraph({ children: [new TextRun({ text: desc, font: "Calibri", size: 18, color: MUTED })] })]
    })
  ]
});

// ============ CONTENT ============
const children = [];

// ---------- COVER ----------
children.push(new Paragraph({ spacing: { before: 2400 }, children: [new TextRun({ text: "" })] }));
children.push(eyebrow("Brief za izradu web sajta · 2026"));
children.push(new Paragraph({
  spacing: { before: 240, after: 120 },
  children: [new TextRun({ text: "Fidelity Consulting", font: "Georgia", size: 72, color: NAVY })]
}));
children.push(new Paragraph({
  spacing: { after: 480 },
  children: [new TextRun({ text: "AI za poslovne odluke. Ne za prezentacije.", font: "Georgia", size: 32, italics: true, color: GOLD })]
}));
children.push(new Paragraph({
  spacing: { after: 320, line: 360 },
  children: [new TextRun({
    text: "Kompletna strategija sajta, vizuelni identitet, tekstovi, SEO smjernice i UX preporuke — sve što treba dizajneru, developeru ili agenciji da izgrade sajt koji odražava ozbiljnost vašeg konsaltinga.",
    font: "Calibri", size: 22, color: GRAPHITE
  })]
}));
children.push(new Paragraph({
  spacing: { before: 1200, after: 80 },
  children: [new TextRun({ text: "PRIPREMIO", font: "Calibri", size: 16, bold: true, color: GOLD, characterSpacing: 80 })]
}));
children.push(new Paragraph({
  spacing: { after: 80 },
  children: [new TextRun({ text: "Fidelity Consulting — interni dokument", font: "Calibri", size: 22, color: NAVY })]
}));
children.push(new Paragraph({
  spacing: { after: 80 },
  children: [new TextRun({ text: "Verzija 1.0 · maj 2026", font: "Calibri", size: 20, color: MUTED })]
}));

// ---------- SADRŽAJ ----------
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(h1("Sadržaj"));

const tocItems = [
  ["1.", "Izvršni rezime", "3"],
  ["2.", "Pozicioniranje i ciljna publika", "4"],
  ["3.", "Vizuelni identitet", "5"],
  ["", "    3.1 Paleta boja", "5"],
  ["", "    3.2 Tipografija", "6"],
  ["", "    3.3 Vizuelni motivi", "6"],
  ["4.", "Struktura sajta i navigacija", "7"],
  ["5.", "Tekstovi homepage-a po sekcijama", "8"],
  ["6.", "Podstranice — kratki tekstovi", "14"],
  ["7.", "Biblioteka CTA poruka", "16"],
  ["8.", "SEO smjernice", "17"],
  ["9.", "UX smjernice", "18"],
  ["10.", "Tehničke i implementacione napomene", "19"],
  ["11.", "Sljedeći koraci", "20"],
];

tocItems.forEach(([num, title, page]) => {
  children.push(new Paragraph({
    spacing: { after: 120 },
    tabStops: [{ type: TabStopType.RIGHT, position: 9000 }],
    children: [
      new TextRun({ text: `${num} `, font: "Calibri", size: 22, bold: true, color: GOLD }),
      new TextRun({ text: title, font: "Calibri", size: 22, color: NAVY }),
      new TextRun({ text: `\t${page}`, font: "Calibri", size: 22, color: MUTED })
    ]
  }));
});

// ---------- 1. IZVRŠNI REZIME ----------
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(eyebrow("01"));
children.push(h1("Izvršni rezime"));

children.push(lead("Sajt Fidelity Consulting-a mora ostaviti utisak ozbiljne konsultantske kuće koja kombinuje finansijsku disciplinu, tehnološku preciznost i strateško povjerenje. Estetika: minimalistička, elegantna, autoritativna. Ton: konsultantski, direktan, bez tehnološkog žargona."));

children.push(p(`Sajt ne smije izgledati kao tipična IT agencija. Nema gradijentnih hero-banera sa rukama koje drže hologram, nema fraza tipa „AI revolucija” ili „budućnost je sada”. Sve mora biti potkrijepljeno konkretnom poslovnom koristi: mjerljive uštede, bolja kontrola, brže odluke, manje rizika.`));

children.push(p("Glavna poruka koju posjetilac mora razumjeti za 8 sekundi: Fidelity Consulting pomaže kompanijama u Crnoj Gori da podatke iz ERP-a, računovodstva i prodaje pretvore u precizne poslovne odluke — kroz spoj finansijske analize, optimizacije procesa i primjene vještačke inteligencije."));

children.push(h3("Strateški principi"));
children.push(bullet("Brojevi prije obećanja — svaka tvrdnja na sajtu mora biti potkrijepljena ili izbjegnuta."));
children.push(bullet("Bijeli prostor je luksuz — koristimo ga obilno, jer to signalizira sigurnost."));
children.push(bullet(`Konkretno prije generičkog — radije pokazujemo „dnevni cash flow za 60 dana” nego „AI rješenja za biznis”.`));
children.push(bullet("Lokalno znanje kao konkurentska prednost — naglašavamo crnogorski/regionalni kontekst."));
children.push(bullet("Brzina kao argument — prvi rezultat za 14–30 dana, ne za 6 mjeseci."));

// ---------- 2. POZICIONIRANJE ----------
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(eyebrow("02"));
children.push(h1("Pozicioniranje i ciljna publika"));

children.push(h3("Pozicioniranje u jednoj rečenici"));
children.push(quote("Konsultantska kuća koja koristi AI i podatke kao precizne instrumente za bolje poslovne odluke — sa razumijevanjem crnogorskog tržišta i finansijskim know-how-om koje IT firme nemaju."));

children.push(h3("Razlika u odnosu na konkurenciju"));

const positionTable = new Table({
  width: { size: 9360, type: WidthType.DXA },
  columnWidths: [3120, 3120, 3120],
  rows: [
    new TableRow({
      tableHeader: true,
      children: ["", "Tipična IT/AI firma", "Fidelity Consulting"].map((t, i) => new TableCell({
        borders: borders(),
        width: { size: 3120, type: WidthType.DXA },
        margins: { top: 140, bottom: 140, left: 160, right: 160 },
        shading: { fill: NAVY, type: ShadingType.CLEAR },
        children: [new Paragraph({ children: [new TextRun({ text: t, font: "Calibri", size: 20, bold: true, color: "FFFFFF" })] })]
      }))
    }),
    ...[
      ["Pristup", "Tehnologija prvo, biznis kasnije", "Biznis prvo, AI kao alat"],
      ["Tim", "Programeri i data scientisti", "Konsultanti, finansijeri, ekonomisti"],
      ["Jezik", "Tehnički žargon", "Menadžerski jezik"],
      ["Vrijeme do rezultata", "3–6 mjeseci do prvog deliverable-a", "14–30 dana do prvog rezultata"],
      ["Mjerenje uspjeha", "Tehnički KPI-evi (preciznost modela)", "Poslovni KPI-evi (uštede, marže)"],
      ["Cijene", "Skupi enterprise licence", "Modularne usluge, transparentno"],
    ].map(([k, a, b]) => new TableRow({
      children: [
        new TableCell({ borders: borders(), width: { size: 3120, type: WidthType.DXA }, margins: { top: 120, bottom: 120, left: 160, right: 160 }, shading: { fill: OFFWHITE, type: ShadingType.CLEAR }, children: [new Paragraph({ children: [new TextRun({ text: k, font: "Calibri", size: 19, bold: true, color: NAVY })] })] }),
        new TableCell({ borders: borders(), width: { size: 3120, type: WidthType.DXA }, margins: { top: 120, bottom: 120, left: 160, right: 160 }, children: [new Paragraph({ children: [new TextRun({ text: a, font: "Calibri", size: 19, color: MUTED })] })] }),
        new TableCell({ borders: borders(), width: { size: 3120, type: WidthType.DXA }, margins: { top: 120, bottom: 120, left: 160, right: 160 }, children: [new Paragraph({ children: [new TextRun({ text: b, font: "Calibri", size: 19, color: NAVY })] })] }),
      ]
    }))
  ]
});
children.push(positionTable);

children.push(h3("Primarna ciljna publika"));
children.push(bullet("Vlasnici i izvršni direktori malih i srednjih kompanija (godišnji prihod 0,5–20 mil EUR)."));
children.push(bullet("Finansijski direktori (CFO) i šefovi controlling-a."));
children.push(bullet("Menadžeri prodaje, nabavke i operacija u kompanijama sa ERP sistemom."));
children.push(bullet("Organizacije koje učestvuju u javnim nabavkama — i one koje sumnjaju da je tender pisan po nekome."));

children.push(h3("Sekundarna publika"));
children.push(bullet("Računovodstvene agencije koje traže alat za bolje izvještavanje za svoje klijente."));
children.push(bullet("Regionalne kompanije (Srbija, BiH, Hrvatska, Sjeverna Makedonija) koje žele lokalnog partnera."));
children.push(bullet("Konsultantske kuće i revizori koji žele AI partnera za zajedničke projekte."));

// ---------- 3. VIZUELNI IDENTITET ----------
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(eyebrow("03"));
children.push(h1("Vizuelni identitet"));

children.push(lead("Estetika koja kombinuje finansijsku gravitas i savremenu tehnološku preciznost. Inspiracija: McKinsey + Stripe + Monocle magazine, ali sa lokalnom dušom."));

children.push(h2("3.1 Paleta boja"));
children.push(muted("Boje su tihe i autoritativne. Navy nosi 70% vizuelnog identiteta, zlato je akcenat za naglašavanje. Izbjegavati gradijente, neon boje, i bilo šta što podsjeća na startup template."));
children.push(blank());

const colorsTable = new Table({
  width: { size: 9360, type: WidthType.DXA },
  columnWidths: [1200, 2400, 1800, 3960],
  rows: [
    new TableRow({
      tableHeader: true,
      children: ["Boja", "Naziv", "HEX", "Upotreba"].map(t => new TableCell({
        borders: borders(),
        width: { size: [1200, 2400, 1800, 3960][["Boja", "Naziv", "HEX", "Upotreba"].indexOf(t)], type: WidthType.DXA },
        margins: { top: 140, bottom: 140, left: 160, right: 160 },
        shading: { fill: NAVY, type: ShadingType.CLEAR },
        children: [new Paragraph({ children: [new TextRun({ text: t, font: "Calibri", size: 20, bold: true, color: "FFFFFF" })] })]
      }))
    }),
    colorRow("Navy (primarna)", NAVY, "Logo, naslovi, dugmad, footer, dominanta"),
    colorRow("Graphite", GRAPHITE, "Body tekst, sekundarni naslovi"),
    colorRow("Zlato (akcenat)", GOLD, "Eyebrow tekstovi, hover, naglasci, italik citati"),
    colorRow("Zlato meko", "E5D4A8", "Pozadinski elementi sa zlatom, suptilni hover"),
    colorRow("Plava (data)", "4A7BC8", "Grafikoni, dashboard elementi, podaci"),
    colorRow("Bijela", "FFFFFF", "Primarna pozadina sadržaja"),
    colorRow("Off-white", OFFWHITE, "Alternativne sekcije, kartice"),
    colorRow("Border", BORDER, "Tanke linije, granice kartica"),
    colorRow("Muted text", MUTED, "Sekundarni tekst, opisi, labele"),
  ]
});
children.push(colorsTable);

children.push(blank());
children.push(h4("Pravila upotrebe"));
children.push(bullet("Navy mora biti dominantna boja na svakoj stranici."));
children.push(bullet("Zlato koristiti suptilno — eyebrow oznake, italik akcenti, hover stanja, ikonice u kontaktu. Nikada kao velike površine."));
children.push(bullet("Plava boja samo unutar grafikona i podataka — nikada kao boja dugmeta ili linka."));
children.push(bullet("Crvena (#B8341B) dozvoljena samo za upozorenja i negativna stanja u dashboard prikazima."));
children.push(bullet("Zelena (#2D7A4B) dozvoljena samo za pozitivna delta upozorenja."));

children.push(h2("3.2 Tipografija"));

const typoTable = new Table({
  width: { size: 9360, type: WidthType.DXA },
  columnWidths: [2400, 2400, 2400, 2160],
  rows: [
    new TableRow({
      tableHeader: true,
      children: ["Rola", "Font", "Veličine", "Karakter"].map((t, i) => new TableCell({
        borders: borders(),
        width: { size: [2400, 2400, 2400, 2160][i], type: WidthType.DXA },
        margins: { top: 140, bottom: 140, left: 160, right: 160 },
        shading: { fill: NAVY, type: ShadingType.CLEAR },
        children: [new Paragraph({ children: [new TextRun({ text: t, font: "Calibri", size: 20, bold: true, color: "FFFFFF" })] })]
      }))
    }),
    ...[
      ["Display (naslovi)", "Fraunces", "40–72px", "Moderni serif sa karakterom, finansijski osjećaj"],
      ["Body (tekst)", "Inter", "15–19px", "Čist, čitljiv, profesionalan sans-serif"],
      ["Mono (podaci)", "JetBrains Mono", "10–13px", "Za brojeve u dashboard prikazima i kod"],
      ["Akcent italik", "Fraunces Italic", "Sve veličine", "Citati, podnaslovi sa karakterom"],
    ].map(r => new TableRow({
      children: r.map((c, i) => new TableCell({
        borders: borders(),
        width: { size: [2400, 2400, 2400, 2160][i], type: WidthType.DXA },
        margins: { top: 120, bottom: 120, left: 160, right: 160 },
        children: [new Paragraph({ children: [new TextRun({ text: c, font: i === 1 ? c.split(' ')[0] : "Calibri", size: 19, color: i === 0 ? NAVY : GRAPHITE, bold: i === 0 })] })]
      }))
    }))
  ]
});
children.push(typoTable);

children.push(blank());
children.push(h4("Pravila tipografije"));
children.push(bullet("Naslovi (H1, H2) — Fraunces 400 weight, letter-spacing -0.02em. Nikad bold serif, to izgleda preglasno."));
children.push(bullet("Body — Inter 400, line-height 1.65–1.75. Velikodušan razmak između redova."));
children.push(bullet("Eyebrow tekstovi (kategorije sekcija) — Inter 500, all caps, letter-spacing 0.18em, zlatna boja."));
children.push(bullet("Brojevi u dashboard mockup-ima — Fraunces 500 za velike (€487.320), JetBrains Mono za male (+12.4%)."));

children.push(h2("3.3 Vizuelni motivi"));
children.push(p(`Bez stock fotografija. Bez fotografija ljudi u oblijelu koji se rukuju. Bez 3D AI mozgova. Bez „digital transformation” apstrakcija.`));
children.push(p("Umjesto toga, vizuelni svijet se gradi od:"));

children.push(bullet("Dashboard fragmenti — male kartice sa stvarnim brojevima, malim grafikonima (line, bar, donut), delta indikatorima."));
children.push(bullet("Suptilna mreža (32px ili 64px) — diskretne linije u pozadini hero sekcije i tamnih banera."));
children.push(bullet("Apstraktne data orbite — koncentrični krugovi sa čvorovima (ERP, CFO, CRM, OPS) za About sekciju."));
children.push(bullet("Linijske ikonice — 1.5px stroke, bez fill-a, navy ili zlatne boje."));
children.push(bullet("Mini grafikoni u solution karticama — sa realnim, ne random-im podacima."));
children.push(bullet("Eventualne fotografije: arhitektura (apstraktne fasade), tekstura papira, štampani izvještaji u krupnom planu — uvijek u prigušenim tonovima."));

// ---------- 4. STRUKTURA SAJTA ----------
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(eyebrow("04"));
children.push(h1("Struktura sajta i navigacija"));

children.push(lead("Glavna navigacija je kratka — pet stavki plus CTA dugme. Ne tjeramo posjetioca da bira između deset opcija. Fokus je na jasnoj putanji ka kontaktu."));

children.push(h3("Glavni meni"));
children.push(p("Pozicija: sticky top, transparentna pozadina sa blur-om, postaje bjela kada se skroluje."));

const menuTable = new Table({
  width: { size: 9360, type: WidthType.DXA },
  columnWidths: [2400, 3000, 3960],
  rows: [
    new TableRow({
      tableHeader: true,
      children: ["Stavka", "Vodi ka", "Svrha"].map((t, i) => new TableCell({
        borders: borders(),
        width: { size: [2400, 3000, 3960][i], type: WidthType.DXA },
        margins: { top: 140, bottom: 140, left: 160, right: 160 },
        shading: { fill: NAVY, type: ShadingType.CLEAR },
        children: [new Paragraph({ children: [new TextRun({ text: t, font: "Calibri", size: 20, bold: true, color: "FFFFFF" })] })]
      }))
    }),
    ...[
      ["O nama", "#about (anchor)", "Ko smo i šta nas razlikuje"],
      ["Usluge", "#services (anchor) / /usluge", "Šest oblasti rada"],
      ["Kako radimo", "#process (anchor)", "Pet koraka procesa"],
      ["Rješenja", "#solutions (anchor) / /rjesenja", "Konkretni moduli koje isporučujemo"],
      ["Sektori", "#sectors (anchor)", "Industrije koje pokrivamo"],
      ["Zakažite konsultacije (CTA)", "#contact / /kontakt", "Glavna konverzija — vidljiva uvijek"],
    ].map(r => new TableRow({
      children: r.map((c, i) => new TableCell({
        borders: borders(),
        width: { size: [2400, 3000, 3960][i], type: WidthType.DXA },
        margins: { top: 120, bottom: 120, left: 160, right: 160 },
        children: [new Paragraph({ children: [new TextRun({ text: c, font: i === 1 ? "Consolas" : "Calibri", size: 19, color: i === 0 ? NAVY : GRAPHITE, bold: i === 0 })] })]
      }))
    }))
  ]
});
children.push(menuTable);

children.push(h3("Struktura homepage-a (redoslijed sekcija)"));
children.push(numbered("Hero — glavna poruka i dva CTA dugmeta + ilustrativni dashboard"));
children.push(numbered(`Trust strip — „Za one koji vode”: CEO, CFO, vlasnici, direktori operacija`));
children.push(numbered("O nama — split layout: tekst lijevo, vizuelni element (data orbit) desno"));
children.push(numbered("Usluge — šest kartica u 3×2 mreži, sa hover stanjem"));
children.push(numbered("Zašto Fidelity Consulting — tamni navy baner sa 6 razloga"));
children.push(numbered("Kako radimo — horizontalna linija sa 5 koraka"));
children.push(numbered("Primjeri rješenja — devet kartica sa mini grafikonima"));
children.push(numbered("Sektori — mreža 4×2 sa ikonicama"));
children.push(numbered("CTA banner — veliki italik citat na navy pozadini"));
children.push(numbered("Kontakt — split layout: info lijevo, forma desno"));
children.push(numbered("Footer — 4 kolone sa brendom, uslugama, kompanijom i pravnim linkovima"));

children.push(h3("Podstranice (faza 2)"));
children.push(bullet("/usluge/ai-u-procesima — detaljna stranica po usluzi"));
children.push(bullet("/usluge/controlling — detaljna stranica"));
children.push(bullet("/usluge/erp-analitika — detaljna stranica"));
children.push(bullet("/usluge/ai-asistenti — detaljna stranica"));
children.push(bullet("/usluge/optimizacija-procesa — detaljna stranica"));
children.push(bullet("/usluge/tenderi — detaljna stranica"));
children.push(bullet("/o-nama — proširena verzija (tim, vrijednosti, istorijat)"));
children.push(bullet("/rjesenja/[modul] — detalji za svako od 9 rješenja"));
children.push(bullet("/blog — analize i članci (preporučeno za SEO)"));
children.push(bullet("/kontakt — proširena kontakt stranica"));
children.push(bullet("/politika-privatnosti, /uslovi-koriscenja — pravne stranice"));

// ---------- 5. TEKSTOVI HOMEPAGE-A ----------
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(eyebrow("05"));
children.push(h1("Tekstovi homepage-a po sekcijama"));

// HERO
children.push(h2("Hero sekcija"));
children.push(h4("Eyebrow"));
children.push(quote("Fidelity Consulting · Podgorica"));
children.push(h4("Glavni naslov (H1)"));
children.push(quote("AI za poslovne odluke. Ne za prezentacije."));
children.push(muted("Druga rečenica naslova ide u italiku zlatne boje, kao kontrapunkt."));
children.push(h4("Podnaslov"));
children.push(quote("Pomažemo kompanijama u Crnoj Gori da podatke iz ERP-a, računovodstva i prodaje pretvore u precizne odluke, mjerljive uštede i bolju kontrolu poslovanja."));
children.push(h4("CTA dugmad"));
children.push(bullet(`Primarno: „Zakažite konsultacije” → vodi ka #contact`));
children.push(bullet(`Sekundarno: „Pogledajte usluge” → vodi ka #services`));
children.push(h4("Trust brojevi (proof strip ispod CTA-a)"));
children.push(bullet("15+ godina poslovnog savjetovanja"));
children.push(bullet("8 sektora pokriveno u regionu"));
children.push(bullet("100% mjerljivih rezultata"));

children.push(divider());

// TRUST
children.push(h2("Trust strip"));
children.push(h4("Tekst"));
children.push(quote("Za one koji vode  ·  CEO  ·  CFO  ·  Vlasnici  ·  Direktori operacija  ·  Menadžeri prodaje"));
children.push(muted("Diskretno, u svjetlijoj sivoj pozadini, sa razdvajanjima tačkom-bullet (·). Bez fotografija ljudi."));

children.push(divider());

// O NAMA
children.push(h2("O nama"));
children.push(h4("Eyebrow"));
children.push(quote("O nama"));
children.push(h4("Naslov (H2)"));
children.push(quote("Konsultanti koji razumiju i finansije i tehnologiju."));
children.push(h4("Body tekst"));
children.push(p("Fidelity Consulting povezuje tri discipline koje rijetko idu zajedno: dubinsko poslovno savjetovanje, finansijsku analizu i primjenu vještačke inteligencije."));
children.push(p("Radimo sa vlasnicima, direktorima i finansijskim rukovodiocima koji znaju da im podaci kriju odgovore — ali nemaju ni vrijeme ni alate da ih izvuku. Naša uloga nije da prodajemo tehnologiju. Naša uloga je da donesemo red, mjerljivost i kontrolu u poslovanje."));
children.push(p("Ne pravimo generička AI rješenja. Pravimo konkretne modele za konkretne probleme — za vašu strukturu troškova, vaše kupce, vaš ERP, vašu industriju."));

children.push(h4("Četiri stuba (kartice ispod teksta)"));
children.push(bullet("Finansije — controlling, analiza, izvještavanje"));
children.push(bullet("Procesi — mapiranje, optimizacija, automatizacija"));
children.push(bullet("Podaci — ERP, BI, dashboard-i, rana upozorenja"));
children.push(bullet("AI — asistenti, analitika, detekcija anomalija"));

children.push(divider());

// USLUGE
children.push(h2("Usluge (šest kartica)"));
children.push(h4("Sekcijski naslov"));
children.push(quote("Šest oblasti u kojima isporučujemo mjerljive rezultate."));
children.push(h4("Sekcijski lead"));
children.push(quote("Svaka usluga je proizvod naše prakse — ne teorije. Razvijena na stvarnim poslovnim problemima, prilagodljiva vašoj veličini i industriji."));

const services = [
  ["01", "AI u poslovnim procesima", "Automatizacija analiza, izvještaja, internih procedura, kontrole dokumenata i ponavljajućih odluka. Manje rutinskog rada, više vremena za strategiju."],
  ["02", "Finansijska analiza i controlling", "Analiza profitabilnosti, likvidnosti, troškova, marži, cash flow-a, zaduženosti i poslovnih rizika. Brojevi koji govore — i nalažu šta dalje."],
  ["03", "ERP i poslovna analitika", "Korišćenje podataka iz vašeg ERP-a za izradu dashboard-a, menadžerskih izvještaja i sistema ranih upozorenja — bez zamjene postojećih sistema."],
  ["04", "AI asistenti za kompanije", "Razvoj internih AI asistenata za finansije, nabavku, prodaju, upravu, pravne poslove i operacije — povezanih sa vašim podacima i procedurama."],
  ["05", "Optimizacija poslovnih procesa", "Mapiranje procesa, identifikacija uskih grla, automatizacija rutinskih zadataka i konkretne preporuke za unapređenje operativne efikasnosti."],
  ["06", "Analiza javnih nabavki i tendera", "AI analiza tenderske dokumentacije, identifikacija rizika i diskriminatornih elemenata, priprema zahtjeva za pojašnjenje i podrška u žalbenim postupcima."],
];

services.forEach(([num, title, desc]) => {
  children.push(new Paragraph({
    spacing: { before: 240, after: 60 },
    children: [
      new TextRun({ text: `${num} · `, font: "Consolas", size: 20, color: GOLD, bold: true }),
      new TextRun({ text: title, font: "Georgia", size: 26, color: NAVY }),
    ]
  }));
  children.push(p(desc, { run: { color: MUTED } }));
});

children.push(new Paragraph({ children: [new PageBreak()] }));

// ZAŠTO
children.push(h2("Zašto Fidelity Consulting"));
children.push(h4("Sekcijski naslov"));
children.push(quote("Pet razloga zbog kojih nas biraju kompanije koje misle ozbiljno."));

const whys = [
  ["01", "Finansije i tehnologija u istoj kući", `Ne morate da prevodite sa „finansijskog” na „IT”. Razumijemo bilans uspjeha i SQL upit — i znamo kako jedno utiče na drugo.`],
  ["02", "Mjerljivi rezultati, ne pilot projekti", "Svaki angažman ima definisan KPI prije početka. Ako ne donosimo mjerljivu vrijednost, ne nastavljamo. Tačka."],
  ["03", "Razumijevanje crnogorskog tržišta", "Lokalni propisi, lokalni ERP sistemi, lokalne navike u izvještavanju. Bez prevođenja stranih predložaka koji ne rade ovdje."],
  ["04", "Praktičan, ne teorijski pristup", "Ne pišemo strategije od 200 strana koje stoje u fioci. Pravimo alat koji koristite od prvog dana — i učite kroz njegovu upotrebu."],
  ["05", "Brza implementacija", `Prvi dashboard za 14 dana. Prvi AI asistent u produkciji za 30 dana. Bez beskonačnih „discovery” faza.`],
  ["06", "Diskrecija po default-u", "Vaši finansijski podaci ostaju kod vas. Naši modeli rade lokalno gdje god je to moguće. NDA je polazna tačka, ne formalnost."],
];

whys.forEach(([num, title, desc]) => {
  children.push(new Paragraph({
    spacing: { before: 200, after: 60 },
    children: [
      new TextRun({ text: `${num}  `, font: "Georgia", size: 28, italics: true, color: GOLD }),
      new TextRun({ text: title, font: "Georgia", size: 24, color: NAVY }),
    ]
  }));
  children.push(p(desc, { run: { color: MUTED } }));
});

children.push(divider());

// PROCESS
children.push(h2("Kako radimo (5 koraka)"));
children.push(h4("Sekcijski naslov"));
children.push(quote("Pet koraka od poslovnog problema do mjerljive uštede."));

const steps = [
  ["1", "Dijagnostika", "Razgovor sa upravom, mapiranje bola, definicija šta želite da znate ili odlučite."],
  ["2", "Analiza podataka", "Pregled ERP-a, finansijskih izvještaja, operativnih podataka. Provjera kvaliteta i pokrivenosti."],
  ["3", "Definisanje modela", "Prijedlog konkretnog AI ili analitičkog rješenja, sa očekivanim KPI-ima i vremenskim okvirom."],
  ["4", "Implementacija", "Razvoj, integracija sa vašim sistemima, testiranje sa stvarnim podacima, obuka korisnika."],
  ["5", "Praćenje i optimizacija", "Mjesečni pregled rezultata, fina podešavanja, širenje na nove procese kada model dokaže vrijednost."],
];
steps.forEach(([num, title, desc]) => {
  children.push(new Paragraph({
    spacing: { before: 200, after: 60 },
    children: [
      new TextRun({ text: `Korak ${num}  ·  `, font: "Calibri", size: 18, color: GOLD, bold: true }),
      new TextRun({ text: title, font: "Georgia", size: 24, color: NAVY }),
    ]
  }));
  children.push(p(desc, { run: { color: MUTED } }));
});

children.push(new Paragraph({ children: [new PageBreak()] }));

// SOLUTIONS
children.push(h2("Primjeri rješenja (9 modula)"));
children.push(h4("Sekcijski lead"));
children.push(quote("Devet rješenja koja su već u upotrebi kod naših klijenata. Svako se prilagođava vašoj strukturi podataka i poslovnoj logici."));

const solutions = [
  ["Finansije", "Cash flow 60 dana", "Dnevna projekcija novčanog toka za narednih 60 dana, sa scenarijima i upozorenjima o potencijalnim nedostacima sredstava."],
  ["Prodaja", "Profitabilnost po kupcu i proizvodu", "Dashboard koji pokazuje stvarnu profitabilnost svakog kupca, proizvoda i sektora — uključujući indirektne troškove i rabate."],
  ["Rizik", "Sistem ranog upozorenja", "Automatska detekcija anomalija u likvidnosti, naplati potraživanja, marži i operativnim pokazateljima. Mejl ili Slack notifikacija."],
  ["Troškovi", "AI analiza troškova i odstupanja", "Automatska klasifikacija troškova, identifikacija odstupanja od budžeta i predlozi za optimizaciju nabavke i logistike."],
  ["Tenderi", "AI asistent za tendere", "Analiza tenderske dokumentacije, identifikacija diskriminatornih elemenata, predlog zahtjeva za izmjenu i pomoć u izradi ponude."],
  ["Prodaja", "Analiza prodajnih trendova", "Detekcija trendova, sezonskih obrazaca i predviđanje prodaje po artiklu, kupcu ili lokaciji — sa preciznošću koju Excel ne može."],
  ["Menadžment", "Automatizovani menadžerski izvještaji", "Dnevni, sedmični i mjesečni izvještaji koji se generišu sami — sa narativnim komentarom, ne samo brojevima."],
  ["Audit", "Detekcija nepravilnosti u podacima", "AI modeli koji prepoznaju neuobičajene transakcije, dvostruka knjiženja, sumnjive obrasce — prije nego što ih primijeti revizor."],
  ["Strategija", "Analiza marži i cjenovne politike", "Detaljna razrada marži po proizvodu, kanalu i kupcu — sa preporukama za rebalans cijena tamo gdje gubite novac."],
];

solutions.forEach(([tag, title, desc]) => {
  children.push(new Paragraph({
    spacing: { before: 180, after: 60 },
    children: [
      new TextRun({ text: `[${tag.toUpperCase()}]  `, font: "Consolas", size: 16, color: GOLD, bold: true }),
      new TextRun({ text: title, font: "Georgia", size: 22, color: NAVY }),
    ]
  }));
  children.push(p(desc, { run: { color: MUTED, size: 20 } }));
});

children.push(divider());

// SECTORS
children.push(h2("Sektori"));
children.push(h4("Sekcijski naslov"));
children.push(quote("Industrije gdje već donosimo razliku."));
children.push(h4("Lista sektora (mreža 4×2 sa ikonicama)"));
children.push(bullet("Trgovina (maloprodaja, veleprodaja)"));
children.push(bullet("Proizvodnja"));
children.push(bullet("Građevinarstvo"));
children.push(bullet("Turizam i hotelijerstvo"));
children.push(bullet("Finansije i osiguranje"));
children.push(bullet("Javne nabavke (ponuđači i kontrolori)"));
children.push(bullet("Distribucija i logistika"));
children.push(bullet("Uslužne djelatnosti"));

children.push(divider());

// CTA BANNER
children.push(h2("CTA banner"));
children.push(h4("Glavni citat (na navy pozadini, italik Fraunces)"));
children.push(quote(`„Imate podatke. Vrijeme je da ih pretvorite u odluke.”  (druga rečenica u zlatnoj boji)`));
children.push(h4("CTA dugme"));
children.push(quote("Zakažite konsultacije → (zlatno dugme sa navy tekstom)"));

children.push(divider());

// CONTACT
children.push(h2("Kontakt"));
children.push(h4("Eyebrow"));
children.push(quote("Kontakt"));
children.push(h4("Glavni naslov"));
children.push(quote("Razgovor traje sat. Promjena traje godinama."));
children.push(h4("Body"));
children.push(p("Prvi razgovor je besplatan i bez obaveze. Sat vremena nam je dovoljno da razumijemo gdje gubite novac ili vrijeme — i da kažemo da li možemo da pomognemo."));

children.push(h4("Kontakt podaci"));
children.push(bullet("Telefon: +382 20 000 000"));
children.push(bullet("E-mail: office@fidelity-consulting.me"));
children.push(bullet("Adresa: Podgorica, Crna Gora"));

children.push(h4("Polja forme"));
children.push(bullet("Ime i prezime — obavezno"));
children.push(bullet("Kompanija — obavezno"));
children.push(bullet("E-mail — obavezno"));
children.push(bullet("Telefon — opciono"));
children.push(bullet(`Oblast interesovanja — dropdown sa 6 usluga + „Nešto drugo”`));
children.push(bullet(`Poruka — textarea, placeholder: „Ukratko: šta je trenutni problem ili pitanje?”`));

children.push(h4("Submit dugme"));
children.push(quote("Pošaljite upit →"));
children.push(h4("Mikro-tekst ispod forme"));
children.push(quote("Odgovaramo u roku od 24 sata. Vaši podaci ostaju kod nas — ne dijelimo ih ni sa kim."));

// ---------- 6. PODSTRANICE ----------
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(eyebrow("06"));
children.push(h1("Podstranice — kratki tekstovi"));

children.push(lead("Za fazu 2: detaljne stranice po usluzi i sekciji. Ovdje su lead tekstovi (hero) i preporučene komponente za svaku."));

children.push(h2("/usluge (hub stranica)"));
children.push(quote("Šest oblasti, jedna metodologija: razumijevanje, analiza, isporuka, kontrola."));
children.push(p("Šta očekujete od konsultanta? Da brzo razumije vaš problem, da donese stvarno rješenje i da ne ostavi za sobom haos. Šest naših usluga pokrivaju cijeli ciklus — od dijagnostike do produkcije."));

children.push(h2("/o-nama (proširena verzija)"));
children.push(quote("Konsultantska kuća za odluke koje moraju da budu tačne iz prve."));
children.push(p("Fidelity Consulting je nastao iz uvjerenja da menadžeri u Crnoj Gori i regionu ne trebaju više teorije — trebaju alate koji rade. Naš tim spaja iskustvo iz revizije, controlling-a, IT industrije i ekonomske analize, sa fokusom na ono što kompanije zaista koriste: brojevi, izvještaji i odluke koje donose razliku."));

children.push(h2("/rjesenja (hub)"));
children.push(quote("Devet modula koji se mogu kombinovati. Niko od naših klijenata ne počinje sa svim devet."));
children.push(p("Većina klijenata kreće sa jednim ili dva modula — najčešće cash flow analiza ili profitabilnost po kupcu — i širi obuhvat kada vidi prve rezultate. Modularnost je svjesna: ne forsiramo veliki angažman tamo gdje je dovoljno fokusirano rješenje."));

children.push(h2("/kontakt (proširena stranica)"));
children.push(quote("Najbolji razgovor je onaj koji počinje pitanjem — ne ponudom."));
children.push(p(`Ako razmišljate o tome da poboljšate izvještavanje, kontrolišete cash flow ili automatizujete dio operativnog rada — prvi korak je razgovor. Bez prezentacija, bez „discovery” faza, bez naplate. Sat vremena, fokusirano pitanje, jasan odgovor da li možemo pomoći.`));

children.push(h2("/blog (preporučeno za SEO)"));
children.push(quote("Kratke analize iz prakse: šta podaci pokazuju, šta menadžeri ne vide, šta AI može a šta ne."));
children.push(p(`Ne pišemo dugačke „thought leadership” članke. Pišemo konkretne analize iz stvarnih projekata — anonimizovane — koje pomažu menadžerima da prepoznaju iste obrasce u svom poslovanju.`));

children.push(h4("Prvih 10 preporučenih naslova za blog"));
children.push(numbered("Zašto Excel više nije dovoljan za cash flow analizu u srednjoj kompaniji"));
children.push(numbered("Sedam upozoravajućih znakova koje ERP već šalje — a niko ih ne čita"));
children.push(numbered("Kako prepoznati diskriminatorni tender prije nego što potrošite vrijeme na ponudu"));
children.push(numbered(`Profitabilnost po kupcu: zašto se „top 10 kupaca” liste skoro uvijek varaju`));
children.push(numbered("AI asistent u finansijskom odjelu: šta zaista oslobađa vrijeme, a šta je marketing"));
children.push(numbered("Šta crnogorske kompanije najčešće propuštaju u kontroli troškova"));
children.push(numbered("Sistem ranog upozorenja: jedna mjera koja predviđa krizu likvidnosti"));
children.push(numbered("ERP analitika bez zamjene ERP-a: kako to radi u praksi"));
children.push(numbered("Kako izgleda dobar menadžerski izvještaj — i zašto većina nije takva"));
children.push(numbered("Optimizacija poslovnih procesa: jeftino rješenje koje skoro uvijek prvo damo klijentima"));

// ---------- 7. CTA BIBLIOTEKA ----------
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(eyebrow("07"));
children.push(h1("Biblioteka CTA poruka"));

children.push(lead(`Različite CTA poruke za različite kontekste. Glavni princip: konkretno, kratko, akciono. Bez „saznajte više”.`));

children.push(h3("Primarna CTA (top of funnel)"));
children.push(bullet("Zakažite konsultacije"));
children.push(bullet("Razgovor traje sat"));
children.push(bullet("Pošaljite upit"));

children.push(h3("Sekundarna CTA (eksploracija)"));
children.push(bullet("Pogledajte usluge"));
children.push(bullet("Vidite kako radimo"));
children.push(bullet("Primjeri rješenja"));

children.push(h3("Mid-funnel CTA (poslije skrolovanja)"));
children.push(bullet("Recite nam vaš problem — ostalo je naš posao"));
children.push(bullet("Imate ERP. Imate podatke. Imate li izvještaje koji vrijede?"));
children.push(bullet("Ako čekate idealan trenutak, već ste zakasnili"));

children.push(h3("Bottom-funnel CTA (kontakt sekcija)"));
children.push(bullet("Pošaljite upit — odgovaramo u 24h"));
children.push(bullet("Pošaljite kratak opis — javljamo se istog dana"));
children.push(bullet("Zakažite besplatan razgovor"));

children.push(h3("Mikro CTA-i (linkovi unutar teksta)"));
children.push(bullet("Vidite konkretne primjere →"));
children.push(bullet("Pročitajte cijelu studiju →"));
children.push(bullet("Saznajte šta dobijate u prvih 30 dana →"));

children.push(h3("CTA za hladne posjetioce (blog, SEO landing)"));
children.push(bullet("Ako imate isti problem — pitajte nas"));
children.push(bullet("Ovaj članak je nastao iz pravog projekta. Imate sličnu situaciju? Pišite nam."));

// ---------- 8. SEO ----------
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(eyebrow("08"));
children.push(h1("SEO smjernice"));

children.push(lead("Crnogorsko tržište je malo, pa konkurencija na ključne riječi nije visoka. Pravilno strukturisan sajt sa relevantnim sadržajem može dominirati za 6–12 mjeseci."));

children.push(h2("Primarne ključne riječi (cnr)"));
children.push(bullet("AI konsultant Crna Gora"));
children.push(bullet("poslovno savjetovanje Crna Gora"));
children.push(bullet("finansijska analiza Podgorica"));
children.push(bullet("controlling konsultant"));
children.push(bullet("ERP analitika Crna Gora"));
children.push(bullet("optimizacija poslovnih procesa"));
children.push(bullet("cash flow analiza"));
children.push(bullet("AI u poslovanju"));
children.push(bullet("analiza javnih nabavki"));
children.push(bullet("tenderi Crna Gora — žalbeni postupak"));

children.push(h2("Long-tail (sadržajne) ključne fraze"));
children.push(bullet("kako uvesti AI u malu kompaniju"));
children.push(bullet("najbolji ERP sistemi za Crnu Goru"));
children.push(bullet("šta sve može AI asistent za finansije"));
children.push(bullet("kako prepoznati diskriminatorni tender"));
children.push(bullet("automatizacija menadžerskih izvještaja"));
children.push(bullet("dnevni izvještaj o cash flow-u"));

children.push(h2("Meta podaci po stranici"));

const seoTable = new Table({
  width: { size: 9360, type: WidthType.DXA },
  columnWidths: [1800, 3300, 4260],
  rows: [
    new TableRow({
      tableHeader: true,
      children: ["Stranica", "Meta title (≤60 znakova)", "Meta description (≤155 znakova)"].map((t, i) => new TableCell({
        borders: borders(),
        width: { size: [1800, 3300, 4260][i], type: WidthType.DXA },
        margins: { top: 140, bottom: 140, left: 160, right: 160 },
        shading: { fill: NAVY, type: ShadingType.CLEAR },
        children: [new Paragraph({ children: [new TextRun({ text: t, font: "Calibri", size: 19, bold: true, color: "FFFFFF" })] })]
      }))
    }),
    seoRow("Homepage", "Fidelity Consulting — AI za poslovne odluke", "AI, finansijska analiza i ERP analitika za kompanije u Crnoj Gori koje žele bolje odluke, kontrolu i mjerljive uštede."),
    seoRow("/o-nama", "O nama — Fidelity Consulting", "Konsultantska kuća koja kombinuje finansije, podatke i AI — sa razumijevanjem crnogorskog tržišta i 15+ godina iskustva."),
    seoRow("/usluge", "Usluge — controlling, AI, ERP analitika", "Šest usluga: AI u procesima, controlling, ERP analitika, AI asistenti, optimizacija procesa i analiza javnih nabavki."),
    seoRow("/usluge/ai-procesi", "AI u poslovnim procesima — Fidelity", "Automatizacija izvještaja, analiza i kontrole dokumenata pomoću AI. Manje rutinskog rada, više strategije."),
    seoRow("/usluge/controlling", "Finansijska analiza i controlling", "Analiza profitabilnosti, likvidnosti, troškova, marži i cash flow-a. Brojevi koji govore — i nalažu šta dalje."),
    seoRow("/usluge/erp-analitika", "ERP i poslovna analitika — Fidelity", "Dashboard-i, izvještaji i rana upozorenja na temelju vaših ERP podataka. Bez zamjene postojećih sistema."),
    seoRow("/usluge/ai-asistenti", "AI asistenti za kompanije", "Interni AI asistenti za finansije, nabavku, prodaju i operacije — povezani sa vašim podacima i procedurama."),
    seoRow("/usluge/optimizacija", "Optimizacija poslovnih procesa", "Mapiranje procesa, identifikacija uskih grla, automatizacija rutinskih zadataka i unapređenje efikasnosti."),
    seoRow("/usluge/tenderi", "Analiza javnih nabavki i tendera", "AI analiza tenderske dokumentacije, identifikacija diskriminatornih elemenata, podrška u žalbenim postupcima."),
    seoRow("/rjesenja", "Rješenja — primjeri AI i analitičkih modula", "Devet konkretnih modula: cash flow 60 dana, profitabilnost po kupcu, sistem ranog upozorenja, AI tender asistent i još."),
    seoRow("/kontakt", "Kontakt — Fidelity Consulting Podgorica", "Zakažite besplatan razgovor. Sat vremena, fokusirano pitanje, jasan odgovor. Odgovaramo u 24h."),
  ]
});
children.push(seoTable);

children.push(h2("Tehnički SEO checklist"));
children.push(bullet("Sitemap.xml automatski generisan i prijavljen na Google Search Console."));
children.push(bullet("Robots.txt sa allow za sve glavne stranice."));
children.push(bullet("Open Graph i Twitter Card metapodaci za sve glavne stranice."));
children.push(bullet("Schema.org ProfessionalService markup na homepage-u."));
children.push(bullet("Lokalni SEO: Google Business Profile sa adresom u Podgorici."));
children.push(bullet("HTTPS (Let's Encrypt ili komercijalni sertifikat)."));
children.push(bullet("Core Web Vitals: LCP < 2.5s, CLS < 0.1, INP < 200ms."));
children.push(bullet("Alt tekstovi na svim slikama (čak i dekorativnim SVG-ovima)."));
children.push(bullet("Lang tag: <html lang=\"cnr\"> ili lang=\"sr\" sa script Latn varijantom."));
children.push(bullet("Canonical URL-ovi na svim stranicama."));

// ---------- 9. UX ----------
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(eyebrow("09"));
children.push(h1("UX smjernice"));

children.push(lead("Sajt mora osjećati se brzo, čisto i pouzdano. Posjetilac nije naviknut na ozbiljan konsultantski sajt — njegov standard je instagram. Naš zadatak je da od prvog ekrana komuniciramo: ovdje se igra na drugom nivou."));

children.push(h2("Glavni UX principi"));
children.push(bullet("Hijerarhija prije dekoracije — naslov mora biti najveći, podnaslov drugi po veličini, CTA treći najuočljiviji element. Sve ostalo je tiše."));
children.push(bullet("Bijeli prostor je strategija — minimalni razmak između sekcija 96px (desktop) i 56px (mobile)."));
children.push(bullet("Jedan glavni CTA po sekciji — ne tjeramo posjetioca da bira između pet linkova. Uvijek znamo šta želimo da uradi."));
children.push(bullet("Hover stanja moraju postojati — svaki interaktivan element ima vidljivu promjenu kada se prijeđe mišem."));
children.push(bullet("Mobile-first — preko 60% saobraćaja u CG je sa mobilnih uređaja. Layout, font-size i touch target moraju biti dizajnirani za telefon prvo."));
children.push(bullet("Animacije kao naglašavanje, ne kao dekoracija — reveal-on-scroll je dobar, parallax i 3D efekti su loši."));

children.push(h2("Brzina i performanse"));
children.push(bullet("Inicijalno učitavanje (homepage): max 1.5s na 4G."));
children.push(bullet("Bez tracking pixela trećih strana koji blokiraju render (Hotjar, FB Pixel — samo ako su neophodni)."));
children.push(bullet("Slike u WebP formatu, lazy-loaded ispod fold-a."));
children.push(bullet("Fontovi sa font-display: swap."));
children.push(bullet("CSS i JS bundled i minified."));

children.push(h2("Pristupačnost (WCAG 2.1 AA)"));
children.push(bullet("Kontrast tekst-pozadina min 4.5:1 za body tekst, 3:1 za naslove."));
children.push(bullet("Sva dugmad i linkovi moraju biti dostupni preko tastature (focus stanja)."));
children.push(bullet("Aria-label na ikonicama bez teksta (npr. meni toggle)."));
children.push(bullet("Forme imaju vidljive labele, ne samo placeholder-e."));
children.push(bullet("Error poruke nisu samo bojom (crveno) — moraju imati i tekst."));

children.push(h2("Forma kontakt — UX detalji"));
children.push(bullet("Labela uvijek iznad polja, ne unutra (placeholder nije zamjena za labelu)."));
children.push(bullet("Inline validacija dok korisnik kuca, ne tek nakon submit-a."));
children.push(bullet("Submit dugme je puna širina forme na mobilnom."));
children.push(bullet(`Nakon submit-a: success poruka i jasno objašnjenje šta slijedi („Javljamo se u 24h”).`));
children.push(bullet("Honeypot polje za spam zaštitu, bez vidljivog CAPTCHA-a (osim ako je neophodno)."));

children.push(h2("Mikro-interakcije"));
children.push(bullet("Hover na service kartici: pozadina postaje navy, tekst bijel, strelica se pojavljuje sa desne strane."));
children.push(bullet("Hover na CTA dugme: blagi lift (translateY -2px) + shadow."));
children.push(bullet("Skrolovanje: nav bar dobija border-bottom kada se skroluje preko 20px."));
children.push(bullet("Reveal animacije: opacity 0→1 + translateY 24→0, trajanje 800ms, easing ease-out."));

// ---------- 10. TEHNIČKE NAPOMENE ----------
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(eyebrow("10"));
children.push(h1("Tehničke i implementacione napomene"));

children.push(h2("Preporučeni stack"));

const techTable = new Table({
  width: { size: 9360, type: WidthType.DXA },
  columnWidths: [2400, 3000, 3960],
  rows: [
    new TableRow({
      tableHeader: true,
      children: ["Sloj", "Preporuka", "Razlog"].map((t, i) => new TableCell({
        borders: borders(),
        width: { size: [2400, 3000, 3960][i], type: WidthType.DXA },
        margins: { top: 140, bottom: 140, left: 160, right: 160 },
        shading: { fill: NAVY, type: ShadingType.CLEAR },
        children: [new Paragraph({ children: [new TextRun({ text: t, font: "Calibri", size: 20, bold: true, color: "FFFFFF" })] })]
      }))
    }),
    ...[
      ["Frontend framework", "Astro ili Next.js", "Statički generisan, brz, SEO-friendly, mali bundle"],
      ["CMS (opciono)", "Sanity, Notion ili Markdown fajlovi", "Da klijent može sam mijenjati tekstove bez developera"],
      ["Hosting", "Vercel ili Netlify", "Globalni CDN, automatski deploy iz Git-a"],
      ["Domen", "fidelity-consulting.me ili .com", ".me za lokalno prepoznavanje, .com za međunarodno"],
      ["Forme", "Formspree, Web3Forms ili custom API", "Bez backend-a, slanje na e-mail"],
      ["Analitika", "Plausible ili Umami (privacy-first)", "Bez kolačića, GDPR-compliant, bez cookie banner-a"],
      ["E-mail", "Google Workspace ili Microsoft 365", "office@fidelity-consulting.me za profesionalnost"],
    ].map(r => new TableRow({
      children: r.map((c, i) => new TableCell({
        borders: borders(),
        width: { size: [2400, 3000, 3960][i], type: WidthType.DXA },
        margins: { top: 120, bottom: 120, left: 160, right: 160 },
        children: [new Paragraph({ children: [new TextRun({ text: c, font: "Calibri", size: 19, color: i === 0 ? NAVY : GRAPHITE, bold: i === 0 })] })]
      }))
    }))
  ]
});
children.push(techTable);

children.push(h2("Page speed targets"));
children.push(bullet("Google PageSpeed: ≥ 95 (mobile), ≥ 98 (desktop)."));
children.push(bullet("First Contentful Paint: < 1.2s."));
children.push(bullet("Largest Contentful Paint: < 2.0s."));
children.push(bullet("Total Blocking Time: < 100ms."));

children.push(h2("Browseri i uređaji za testiranje"));
children.push(bullet("Chrome, Safari, Firefox, Edge (poslednje dvije verzije)."));
children.push(bullet("iOS Safari (iPhone SE do iPhone 16 Pro Max)."));
children.push(bullet("Android Chrome (Galaxy A50 do S24 Ultra)."));
children.push(bullet("iPad / Android tablet (portrait i landscape)."));

children.push(h2("Sigurnost i privatnost"));
children.push(bullet("HTTPS svuda, sa redirekcijom HTTP → HTTPS."));
children.push(bullet("Politika privatnosti (GDPR + crnogorski Zakon o zaštiti podataka o ličnosti)."));
children.push(bullet("Cookie banner samo ako se koriste tracking cookie-i. Sa privacy-first analitikom — nije potreban."));
children.push(bullet("Forme koriste honeypot ili reCAPTCHA v3 (nevidljiva)."));
children.push(bullet("Rate limiting na endpoint-u za slanje forme."));

// ---------- 11. SLJEDEĆI KORACI ----------
children.push(new Paragraph({ children: [new PageBreak()] }));
children.push(eyebrow("11"));
children.push(h1("Sljedeći koraci"));

children.push(lead("Ovaj brief je polazna tačka. Sljedeći koraci su konkretni i sekvencijalni."));

children.push(h3("Faza 1 — Dizajn i homepage (2–3 sedmice)"));
children.push(bullet("Finaliziranje vizuelnog identiteta (logo, paleta, tipografija) — 1 sedmica."));
children.push(bullet("Dizajn homepage-a u Figmi (desktop + mobile) — 1 sedmica."));
children.push(bullet("Klijentski review i 1–2 runde revizije — 3 dana."));
children.push(bullet("Razvoj homepage-a (frontend) — 1 sedmica."));

children.push(h3("Faza 2 — Podstranice i CMS (3–4 sedmice)"));
children.push(bullet("Dizajn šablona za podstranice (usluge, rješenja, kontakt) — 1 sedmica."));
children.push(bullet("Razvoj podstranica — 2 sedmice."));
children.push(bullet("Integracija CMS-a (ako se koristi) — 3 dana."));
children.push(bullet("Postavka analitike, forme, SEO osnove — 2 dana."));

children.push(h3("Faza 3 — Blog i sadržajna strategija (kontinuirano)"));
children.push(bullet("Pisanje prvih 5 blog članaka — paralelno sa razvojem."));
children.push(bullet("Plan publikovanja: 1 članak svake 2 sedmice."));
children.push(bullet("Mjesečni SEO pregled i prilagođavanje."));

children.push(h3("Faza 4 — Lansiranje i promocija"));
children.push(bullet("Soft launch — slanje linka klijentima i mreži za prvi feedback."));
children.push(bullet("LinkedIn objava sa lansiranjem."));
children.push(bullet("Saopštenje za regionalne medije (Vijesti, Pobjeda, Bankar.me)."));
children.push(bullet("Postavljanje Google Business Profile-a."));

children.push(divider());

children.push(h3("Procijenjeni budžet (orijentacioni)"));
children.push(bullet("Dizajn (homepage + 5 podstranica + design system): 2.500–4.000 EUR"));
children.push(bullet("Razvoj (frontend, CMS, forme, deploy): 3.500–6.000 EUR"));
children.push(bullet("Sadržaj (pisanje + lektura): 800–1.500 EUR"));
children.push(bullet("Hosting i alati (godišnje): 200–400 EUR"));
children.push(bullet("Ukupno za fazu 1+2: 7.000–11.900 EUR"));

children.push(divider());

children.push(h3("Mjerenje uspjeha sajta"));
children.push(bullet("Broj poslatih kontakt formi mjesečno (cilj: 15+ nakon 6 mjeseci)."));
children.push(bullet("Pozicija u Google rezultatima za 5 glavnih ključnih riječi."));
children.push(bullet("Vrijeme provedeno na sajtu (cilj: > 2 minute u prosjeku)."));
children.push(bullet("Bounce rate (cilj: < 50%)."));
children.push(bullet("Conversion rate posjetilac → kontakt (cilj: > 2%)."));

children.push(blank());
children.push(blank());

children.push(quote(`„Sajt nije marketing. Sajt je obećanje. Naš obećanje je da svaka stranica, svaki paragraf i svaka slika izgledaju kao da ih je radila kompanija kojoj biste povjerili svoje finansije.`));

// ============ DOCUMENT ============
const doc = new Document({
  creator: "Fidelity Consulting",
  title: "Brief za izradu web sajta — Fidelity Consulting",
  description: "Strategija, vizuelni identitet, tekstovi i SEO smjernice za novi web sajt.",
  styles: {
    default: {
      document: { run: { font: "Calibri", size: 22 } }
    },
    paragraphStyles: [
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 44, font: "Georgia", color: NAVY }, paragraph: { spacing: { before: 480, after: 240 }, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 32, font: "Georgia", color: NAVY }, paragraph: { spacing: { before: 360, after: 180 }, outlineLevel: 1 } },
      { id: "Heading3", name: "Heading 3", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { size: 26, font: "Georgia", color: NAVY }, paragraph: { spacing: { before: 280, after: 140 }, outlineLevel: 2 } },
    ]
  },
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [{ level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } }, run: { color: GOLD } } }]
      },
      {
        reference: "numbers",
        levels: [{ level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.LEFT,
          style: { paragraph: { indent: { left: 720, hanging: 360 } }, run: { color: GOLD, bold: true } } }]
      },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 11906, height: 16838 }, // A4
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    headers: {
      default: new Header({
        children: [new Paragraph({
          alignment: AlignmentType.RIGHT,
          children: [new TextRun({ text: "Fidelity Consulting · Brief sajta", font: "Calibri", size: 16, color: MUTED })]
        })]
      })
    },
    footers: {
      default: new Footer({
        children: [new Paragraph({
          alignment: AlignmentType.CENTER,
          children: [
            new TextRun({ text: "— ", font: "Calibri", size: 16, color: MUTED }),
            new TextRun({ children: [PageNumber.CURRENT], font: "Calibri", size: 16, color: GOLD, bold: true }),
            new TextRun({ text: " —", font: "Calibri", size: 16, color: MUTED })
          ]
        })]
      })
    },
    children: children
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("/sessions/quirky-compassionate-albattani/mnt/outputs/Fidelity-Consulting-Brief.docx", buffer);
  console.log("OK — fajl napravljen");
});
