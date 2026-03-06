import { Document, Packer, Paragraph, Table, TableRow, TableCell, TextRun, WidthType, BorderStyle, HeadingLevel, AlignmentType } from "docx";
import { writeFileSync } from "fs";

const navy = "06038D";
const gray = "616161";

function heading(text, level = HeadingLevel.HEADING_1) {
  return new Paragraph({ heading: level, spacing: { before: 300, after: 100 }, children: [new TextRun({ text, bold: true, color: navy })] });
}

function para(text, opts = {}) {
  return new Paragraph({ spacing: { after: 80 }, children: [new TextRun({ text, size: 20, color: opts.color || "333333", ...opts })] });
}

function cell(text, opts = {}) {
  return new TableCell({
    width: opts.width ? { size: opts.width, type: WidthType.PERCENTAGE } : undefined,
    children: [new Paragraph({ children: [new TextRun({ text, size: 20, bold: opts.bold, color: opts.color || "333333" })] })],
    margins: { top: 40, bottom: 40, left: 80, right: 80 },
  });
}

function headerCell(text, width) {
  return new TableCell({
    width: { size: width, type: WidthType.PERCENTAGE },
    shading: { fill: "EEF0FF" },
    children: [new Paragraph({ children: [new TextRun({ text, size: 20, bold: true, color: navy })] })],
    margins: { top: 60, bottom: 60, left: 80, right: 80 },
  });
}

function makeTable(headers, widths, rows) {
  const headerRow = new TableRow({ children: headers.map((h, i) => headerCell(h, widths[i])) });
  const dataRows = rows.map(r => new TableRow({ children: r.map((c, i) => cell(c, { width: widths[i] })) }));
  return new Table({
    width: { size: 100, type: WidthType.PERCENTAGE },
    rows: [headerRow, ...dataRows],
  });
}

const doc = new Document({
  sections: [{
    properties: { page: { margin: { top: 720, bottom: 720, left: 900, right: 900 } } },
    children: [
      // Title
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 200 }, children: [
        new TextRun({ text: "LANDING PAGE DESIGN", size: 36, bold: true, color: navy }),
      ]}),
      new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 400 }, children: [
        new TextRun({ text: "Input Checklist", size: 28, color: gray }),
      ]}),
      para("Dien day du thong tin ben duoi truoc khi bat dau design."),
      para("Muc da co danh dau [x], chua co danh dau [ ]. Fill vao cot 'Gia tri' cho cac muc trong."),
      new Paragraph({ spacing: { after: 200 } }),

      // A. BRAND SYSTEM
      heading("A. BRAND SYSTEM", HeadingLevel.HEADING_2),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["1", "Primary color", "[x]", "#06038D (navy)"],
        ["2", "Accent/CTA color", "[x]", "#E8453C (coral)"],
        ["3", "Gradient", "[x]", "#06038D 0% → #FF7675 100%"],
        ["4", "Heading font", "[x]", "Poppins 700"],
        ["5", "Body font", "[x]", "Inter 400/500"],
        ["6", "Logo file", "[x]", "brand-assets/logo-avada.png"],
        ["7", "Heading text color", "[ ]", "Navy #06038D hay gan den #1A1A2E?"],
        ["8", "Body text color", "[ ]", "Hien dung #616161 — xac nhan hoac doi"],
        ["9", "Link/hover color", "[ ]", ""],
        ["10", "Background colors", "[ ]", "Section nao trang, xam nhat, navy?"],
        ["11", "Button corner radius", "[ ]", "Pill (tron) hay rounded (8-12px)?"],
        ["12", "Button style", "[ ]", "Solid / gradient / co shadow?"],
      ]),
      new Paragraph({ spacing: { after: 200 } }),

      // B. TYPOGRAPHY
      heading("B. TYPOGRAPHY SPECS", HeadingLevel.HEADING_2),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["13", "H1 size / line-height", "[x]", "64px / 72px"],
        ["14", "H2 size / line-height", "[x]", "48px / 72px"],
        ["15", "H3 size (card titles)", "[ ]", "20px? 24px?"],
        ["16", "Body text size", "[x]", "18px"],
        ["17", "Small/label text size", "[ ]", "14px? 12px?"],
        ["18", "Font weight rules", "[ ]", "Khi nao 600 vs 700? Body bold hay medium?"],
      ]),
      new Paragraph({ spacing: { after: 200 } }),

      // C. LAYOUT
      heading("C. LAYOUT & STRUCTURE", HeadingLevel.HEADING_2),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["19", "Page width", "[x]", "1440px"],
        ["20", "Content max-width", "[ ]", "1200px? 1280px?"],
        ["21", "Section padding (doc)", "[ ]", "80px? 100px? 120px?"],
        ["22", "Section padding (ngang)", "[ ]", "80px? 120px?"],
        ["23", "Card gap", "[ ]", "24px? 32px?"],
        ["24", "Layout reference", "[ ]", "Map tung section voi reference (VD: hero giong Chatty)"],
      ]),
      new Paragraph({ spacing: { after: 200 } }),

      // D. CONTENT
      heading("D. CONTENT (theo tung section)", HeadingLevel.HEADING_2),

      // D1. Navigation
      heading("D1. Navigation", HeadingLevel.HEADING_3),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["25", "Nav links", "[x]", "Products, Solutions, Resources"],
        ["26", "Nav CTA text", "[x]", "Get Started Free"],
      ]),
      new Paragraph({ spacing: { after: 150 } }),

      // D2. Hero
      heading("D2. Hero Section", HeadingLevel.HEADING_3),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["27", "Hero headline", "[x]", "Take Control of Conversions Inside Your Cart"],
        ["28", "Hero subtext", "[x]", "Increase order value and reduce drop off..."],
        ["29", "Hero CTA text", "[x]", "Get started for free"],
        ["30", "Hero image/mockup", "[ ]", "Anh that, screenshot app, hoac mo ta mockup"],
        ["31", "Hero badge text", "[ ]", "Built for Shopify — giu hay doi?"],
      ]),
      new Paragraph({ spacing: { after: 150 } }),

      // D3. Trusted By
      heading("D3. Trusted By / Logos", HeadingLevel.HEADING_3),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["32", "Brand logos", "[ ]", "Dung logo Joy Loyalty hay co logo rieng?"],
        ["33", "So hang logo", "[ ]", "1 hang hay 2 hang? Co marquee animation?"],
      ]),
      new Paragraph({ spacing: { after: 150 } }),

      // D4. Features
      heading("D4. Features Section", HeadingLevel.HEADING_3),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["34", "Layout kieu gi", "[ ]", "3 cards ngang / checklist + mockup / khac?"],
        ["35", "Feature 1 content", "[x]", "Grow Cart Value — 3 bullet points"],
        ["36", "Feature 2 content", "[x]", "Reduce Drop Off — 3 bullet points"],
        ["37", "Feature 3 content", "[x]", "Trust Signals — 3 bullet points"],
        ["38", "Feature images/mockups", "[ ]", "Moi feature co anh rieng khong?"],
      ]),
      new Paragraph({ spacing: { after: 150 } }),

      // D5. Brand Touchpoint
      heading("D5. Brand Touchpoint", HeadingLevel.HEADING_3),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["39", "Content", "[x]", "Customize + responsive — 2 bullet points"],
        ["40", "Image/screenshot", "[ ]", "CSV ghi 'anh' — can anh that hoac mo ta"],
      ]),
      new Paragraph({ spacing: { after: 150 } }),

      // D6. Stats
      heading("D6. Stats Section", HeadingLevel.HEADING_3),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["41", "Co can stats section?", "[ ]", "Nhu Chatty: 20K+, 50M+, $1M+"],
        ["42", "So lieu cu the", "[ ]", "Cac con so va label?"],
      ]),
      new Paragraph({ spacing: { after: 150 } }),

      // D7. Testimonials
      heading("D7. Testimonials", HeadingLevel.HEADING_3),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["43", "Testimonial 1", "[x]", "Timond — United States"],
        ["44", "Testimonial 2", "[x]", "Aviveta — Finland"],
        ["45", "Testimonial 3", "[x]", "BF Professionals — India"],
        ["46", "Testimonial 4", "[x]", "M2C Global Hub — India"],
        ["47", "Layout", "[ ]", "2x2 grid / 1 hang ngang / carousel?"],
      ]),
      new Paragraph({ spacing: { after: 150 } }),

      // D8. Final CTA
      heading("D8. Final CTA", HeadingLevel.HEADING_3),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["48", "Headline", "[x]", "Turn Your Cart into a Revenue Driver"],
        ["49", "Subtext", "[x]", "Make every cart session count..."],
        ["50", "CTA button text", "[x]", "Start for free now"],
      ]),
      new Paragraph({ spacing: { after: 150 } }),

      // D9. Footer
      heading("D9. Footer", HeadingLevel.HEADING_3),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["51", "Footer links", "[ ]", "Privacy, Terms, Contact — du chua?"],
        ["52", "Social links", "[ ]", "Instagram, Twitter, LinkedIn...?"],
      ]),
      new Paragraph({ spacing: { after: 200 } }),

      // E. VISUAL EFFECTS
      heading("E. VISUAL EFFECTS & DECORATIVE", HeadingLevel.HEADING_2),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["53", "Card shadow style", "[ ]", "Navy-tinted? Muc do dam nhat?"],
        ["54", "Decorative elements", "[ ]", "Dots, blobs, curves hay giu clean?"],
        ["55", "Icon style", "[ ]", "Outline (Lucide) / Filled / Emoji / Custom?"],
        ["56", "Image treatment", "[ ]", "Gradient overlay? Border radius? Shadow?"],
        ["57", "Testimonial card style", "[ ]", "Border? Background? Avatar style?"],
        ["58", "Section dividers", "[ ]", "Line / gradient / khong co?"],
        ["59", "Highlight text style", "[ ]", "Gradient, coral, hay khong highlight?"],
      ]),
      new Paragraph({ spacing: { after: 200 } }),

      // F. RESPONSIVE
      heading("F. RESPONSIVE & INTERACTION", HeadingLevel.HEADING_2),
      makeTable(["#", "Thong tin", "Status", "Gia tri"], [5, 30, 10, 55], [
        ["60", "Mobile layout", "[ ]", "Can design mobile khong?"],
        ["61", "Hover states", "[ ]", "Button hover, card hover, link hover"],
        ["62", "Animation", "[ ]", "Fade-in / slide / khong animation?"],
        ["63", "Scroll effects", "[ ]", "Parallax, sticky nav, fade-on-scroll?"],
      ]),
      new Paragraph({ spacing: { after: 300 } }),

      // Summary
      heading("TONG KET", HeadingLevel.HEADING_2),
      para("Tong items: 63"),
      para("Da co: 22"),
      para("Chua co: 41"),
      new Paragraph({ spacing: { after: 150 } }),
      heading("TOP 5 QUAN TRONG NHAT CAN BO SUNG:", HeadingLevel.HEADING_3),
      para("1. Hero image/mockup (#30) — khong co thi hero bi trong"),
      para("2. Layout reference chi tiet (#24) — section nao giong Chatty, section nao khac"),
      para("3. Heading/body text color chinh xac (#7, #8)"),
      para("4. Decorative elements (#54) — co hay khong"),
      para("5. Feature section layout (#34) — 3 cards hay 2-column"),
      new Paragraph({ spacing: { after: 300 } }),
      new Paragraph({ alignment: AlignmentType.CENTER, children: [
        new TextRun({ text: "File nay dung lam template cho moi landing page moi. Fill day du truoc khi bat dau design.", size: 18, italics: true, color: gray }),
      ]}),
    ],
  }],
});

const buffer = await Packer.toBuffer(doc);
writeFileSync("landing-page-checklist.docx", buffer);
console.log("Done: landing-page-checklist.docx");
