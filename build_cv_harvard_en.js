const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  BorderStyle, TabStopType, TabStopPosition, LevelFormat, convertInchesToTwip,
} = require("docx");

const FONT = "Times New Roman";
const NAME_SIZE = 30; // 15pt
const CONTACT_SIZE = 19; // 9.5pt
const SECTION_SIZE = 21; // 10.5pt
const BODY_SIZE = 21; // 10.5pt

const bottomBorder = {
  bottom: { style: BorderStyle.SINGLE, size: 4, color: "000000", space: 2 },
};

function sectionHeading(text) {
  return new Paragraph({
    spacing: { before: 220, after: 90 },
    border: bottomBorder,
    children: [
      new TextRun({ text: text.toUpperCase(), bold: true, font: FONT, size: SECTION_SIZE }),
    ],
  });
}

// Left text + right-aligned text on the same line, using a right tab stop.
function splitLine({ left, right, leftBold, rightItalic, spacingBefore = 60, spacingAfter = 0 }) {
  return new Paragraph({
    spacing: { before: spacingBefore, after: spacingAfter },
    tabStops: [{ type: TabStopType.RIGHT, position: TabStopPosition.MAX }],
    children: [
      new TextRun({ text: left, bold: !!leftBold, italics: !!leftBold ? false : false, font: FONT, size: BODY_SIZE }),
      new TextRun({ text: "\t" + right, italics: !!rightItalic, font: FONT, size: BODY_SIZE }),
    ],
  });
}

function bullet(text) {
  return new Paragraph({
    numbering: { reference: "bullets", level: 0 },
    spacing: { after: 40 },
    children: [new TextRun({ text, font: FONT, size: BODY_SIZE })],
  });
}

function placeholder(text) {
  return new TextRun({ text, italics: true, font: FONT, size: BODY_SIZE, color: "808080" });
}

const doc = new Document({
  numbering: {
    config: [
      {
        reference: "bullets",
        levels: [
          {
            level: 0,
            format: LevelFormat.BULLET,
            text: "•",
            alignment: AlignmentType.LEFT,
            style: { paragraph: { indent: { left: convertInchesToTwip(0.28), hanging: convertInchesToTwip(0.18) } } },
          },
        ],
      },
    ],
  },
  sections: [
    {
      properties: {
        page: {
          size: { width: 12240, height: 15840 }, // US Letter
          margin: { top: 720, bottom: 720, left: 1080, right: 1080 }, // 0.5" top/bottom, 0.75" sides
        },
      },
      children: [
        // ---------- Header ----------
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 40 },
          children: [new TextRun({ text: "SAMUEL GONZALEZ", bold: true, font: FONT, size: NAME_SIZE })],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 30 },
          children: [
            new TextRun({ text: "Bogotá, Colombia", font: FONT, size: CONTACT_SIZE }),
            new TextRun({ text: "  |  ", font: FONT, size: CONTACT_SIZE }),
            new TextRun({ text: "samuel.gonz1210@gmail.com", font: FONT, size: CONTACT_SIZE }),
            new TextRun({ text: "  |  ", font: FONT, size: CONTACT_SIZE }),
            new TextRun({ text: "+57 320 476 2393", font: FONT, size: CONTACT_SIZE }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 0 },
          children: [
            placeholder("[linkedin.com/in/your-username]"),
            new TextRun({ text: "  |  ", font: FONT, size: CONTACT_SIZE }),
            placeholder("[github.com/your-username]"),
          ],
        }),

        // ---------- Education ----------
        sectionHeading("Education"),
        splitLine({
          left: "Universidad Autónoma de Nariño (Villavicencio campus)",
          right: "Villavicencio, Colombia",
          leftBold: true,
          spacingBefore: 20,
        }),
        splitLine({
          left: "Computer Engineering — degree in progress",
          right: "[Expected graduation date]",
          rightItalic: true,
        }),

        // ---------- Experience ----------
        sectionHeading("Professional Experience"),

        splitLine({ left: "Suditec", right: "Villavicencio, Colombia", leftBold: true, spacingBefore: 20 }),
        splitLine({
          left: "Professional Intern",
          right: "Mar 16, 2026 – May 28, 2026",
          rightItalic: true,
        }),
        bullet("Installed and laid fiber optic cable for telecommunications infrastructure."),
        bullet("Performed structured UTP cabling and electronic connections."),
        bullet("Configured network equipment and routers."),

        splitLine({ left: "Sediam", right: "Colombia", leftBold: true, spacingBefore: 140 }),
        splitLine({
          left: "Developer & Sales/Client Testing Engineer",
          right: "Feb 18, 2024 – Dec 25, 2024 (10 months)",
          rightItalic: true,
        }),
        bullet(
          "Acted as the link between the technical team and clients, presenting and validating the scope of each project before development."
        ),
        bullet(
          "Developed full-stack features for ScableFlow with Next.js and React, including a multi-step appointment scheduling form and an admin leads dashboard."
        ),
        bullet(
          "Designed the data model and queries in PostgreSQL via Prisma ORM to manage client requests and site content."
        ),
        bullet(
          "Configured and deployed the application on a VPS server, including secure SSH access, deployment process automation, and corporate email setup on a custom domain."
        ),
        bullet(
          "Helped build chatbots with n8n and integrate external APIs for ScableFlow's automation products."
        ),

        // ---------- Projects ----------
        sectionHeading("Projects"),
        splitLine({ left: "ScableFlow — Automation & Artificial Intelligence Platform", right: "", leftBold: true, spacingBefore: 20 }),
        bullet(
          "Website and admin dashboard built with Next.js, React, Prisma, and PostgreSQL; deployed on our own VPS server."
        ),
        splitLine({ left: "Automated Backups with Python", right: "", leftBold: true, spacingBefore: 100 }),
        bullet(
          "Personal script that compresses and backs up folders on a schedule, with logging and automatic cleanup of old backups."
        ),
        splitLine({ left: "VPS Setup & Deployment", right: "", leftBold: true, spacingBefore: 100 }),
        bullet(
          "Set up a server from scratch: SSH access, custom domain, DNS records, and a repeatable deployment workflow."
        ),

        // ---------- Skills ----------
        sectionHeading("Technical Skills"),
        new Paragraph({
          spacing: { before: 20, after: 40 },
          children: [
            new TextRun({ text: "Languages: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({ text: "Java (basic), Python (intermediate)", font: FONT, size: BODY_SIZE }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Frameworks & Libraries: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({ text: "React (basic), Next.js (basic)", font: FONT, size: BODY_SIZE }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Databases: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({ text: "SQL (basic), Prisma ORM (basic)", font: FONT, size: BODY_SIZE }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Tools: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({ text: "Git", font: FONT, size: BODY_SIZE }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Automation: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({
              text: "n8n for chatbots and workflows (basic), API integration (basic)",
              font: FONT,
              size: BODY_SIZE,
            }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "APIs & Digital Marketing: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({
              text: "WhatsApp Business API (basic), Instagram/Meta API (basic), Meta Marketing API for landing pages (basic)",
              font: FONT,
              size: BODY_SIZE,
            }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Infrastructure: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({
              text: "VPS server administration (intermediate), domain and corporate email configuration (intermediate)",
              font: FONT,
              size: BODY_SIZE,
            }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Languages Spoken: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({ text: "Spanish (native), English (B1)", font: FONT, size: BODY_SIZE }),
          ],
        }),
        new Paragraph({
          spacing: { after: 0 },
          children: [
            new TextRun({ text: "Soft Skills: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({ text: "teamwork, customer care and client handling", font: FONT, size: BODY_SIZE }),
          ],
        }),
      ],
    },
  ],
});

Packer.toBuffer(doc).then((buffer) => {
  require("fs").writeFileSync("CV_Samuel_Gonzalez_Harvard_EN.docx", buffer);
  console.log("done");
});
