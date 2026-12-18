
const {
  Document, Packer, Paragraph, TextRun, AlignmentType,
  LevelFormat, BorderStyle, TabStopType
} = require('docx');
const fs = require('fs');

const data = JSON.parse(fs.readFileSync(process.argv[2], 'utf8'));
const ACCENT = "1F4E79";
const BLACK = "1A1A1A";
const GRAY = "555555";

const sectionHeader = (text) => new Paragraph({
  spacing: { before: 120, after: 40 },
  border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: ACCENT, space: 1 } },
  children: [new TextRun({ text, bold: true, size: 20, font: "Calibri", color: ACCENT })]
});

const bullet = (text) => new Paragraph({
  numbering: { reference: "bullets", level: 0 },
  spacing: { before: 20, after: 20 },
  children: [new TextRun({ text, size: 18, font: "Calibri", color: BLACK })]
});

const jobHeader = (title, company, dates) => new Paragraph({
  spacing: { before: 80, after: 20 },
  tabStops: [{ type: TabStopType.RIGHT, position: 9360 }],
  children: [
    new TextRun({ text: title, bold: true, size: 19, font: "Calibri", color: BLACK }),
    new TextRun({ text: `, ${company}`, size: 19, font: "Calibri", color: GRAY }),
    new TextRun({ text: `\t${dates}`, size: 17, font: "Calibri", color: GRAY, italics: true }),
  ]
});

const children = [
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 40 },
    children: [new TextRun({ text: "ALEX MORGAN", bold: true, size: 36, font: "Calibri", color: ACCENT })]
  }),
  new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 60 },
    children: [new TextRun({ text: "Pune, India  |  alex.morgan@example.com  |  linkedin.com/in/example", size: 17, font: "Calibri", color: GRAY })]
  }),
  sectionHeader("SUMMARY"),
  new Paragraph({
    spacing: { before: 40, after: 60 },
    children: [new TextRun({ text: data.summary, size: 18, font: "Calibri", color: BLACK })]
  }),
  sectionHeader("PROFESSIONAL EXPERIENCE"),
];

data.experience.forEach(job => {
  children.push(jobHeader(job.title, job.company, job.dates));
  job.bullets.forEach(b => children.push(bullet(b)));
});

children.push(sectionHeader("EDUCATION"));
children.push(new Paragraph({
  spacing: { before: 60, after: 20 },
  tabStops: [{ type: TabStopType.RIGHT, position: 9360 }],
  children: [
    new TextRun({ text: "B.Com (Hons.), Example University", bold: true, size: 19, font: "Calibri" }),
    new TextRun({ text: "\t2021 \u2013 2024", size: 17, font: "Calibri", color: GRAY, italics: true }),
  ]
}));
children.push(new Paragraph({
  spacing: { before: 0, after: 60 },
  children: [new TextRun({ text: "CGPA: 8.0 / 10", size: 17, font: "Calibri", color: GRAY })]
}));

children.push(sectionHeader("SKILLS & CERTIFICATIONS"));
children.push(new Paragraph({
  spacing: { before: 40, after: 20 },
  children: [
    new TextRun({ text: "Tools:  ", bold: true, size: 18, font: "Calibri" }),
    new TextRun({ text: data.skills.tools, size: 18, font: "Calibri" })
  ]
}));
children.push(new Paragraph({
  spacing: { before: 20, after: 20 },
  children: [
    new TextRun({ text: "Analytics:  ", bold: true, size: 18, font: "Calibri" }),
    new TextRun({ text: data.skills.analytics, size: 18, font: "Calibri" })
  ]
}));
children.push(new Paragraph({
  spacing: { before: 20, after: 60 },
  children: [
    new TextRun({ text: "Certifications:  ", bold: true, size: 18, font: "Calibri" }),
    new TextRun({ text: "Google Data Analytics \u2014 Coursera", size: 18, font: "Calibri" })
  ]
}));

children.push(sectionHeader("KEY PROJECTS"));
data.projects.forEach(p => {
  children.push(new Paragraph({
    spacing: { before: 40, after: 20 },
    children: [
      new TextRun({ text: p.name + ":  ", bold: true, size: 18, font: "Calibri" }),
      new TextRun({ text: p.description, size: 18, font: "Calibri" })
    ]
  }));
});

const doc = new Document({
  numbering: {
    config: [{
      reference: "bullets",
      levels: [{
        level: 0, format: LevelFormat.BULLET, text: "\u2022",
        alignment: AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 360, hanging: 200 } } }
      }]
    }]
  },
  sections: [{
    properties: {
      page: {
        size: { width: 12240, height: 15840 },
        margin: { top: 720, right: 900, bottom: 720, left: 900 }
      }
    },
    children
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync(process.argv[3], buffer);
});
