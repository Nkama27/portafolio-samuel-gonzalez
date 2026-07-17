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
            new TextRun({ text: "320 476 2393", font: FONT, size: CONTACT_SIZE }),
          ],
        }),
        new Paragraph({
          alignment: AlignmentType.CENTER,
          spacing: { after: 0 },
          children: [
            placeholder("[linkedin.com/in/tu-usuario]"),
            new TextRun({ text: "  |  ", font: FONT, size: CONTACT_SIZE }),
            placeholder("[github.com/tu-usuario]"),
          ],
        }),

        // ---------- Education ----------
        sectionHeading("Formación Académica"),
        splitLine({
          left: "Universidad Autónoma de Nariño (sede Villavicencio)",
          right: "Villavicencio, Colombia",
          leftBold: true,
          spacingBefore: 20,
        }),
        splitLine({
          left: "Ingeniería Informática — en proceso de titulación",
          right: "[Fecha estimada de grado]",
          rightItalic: true,
        }),

        // ---------- Experience ----------
        sectionHeading("Experiencia Profesional"),

        splitLine({ left: "Suditec", right: "Villavicencio, Colombia", leftBold: true, spacingBefore: 20 }),
        splitLine({
          left: "Practicante Profesional",
          right: "16 mar 2026 – 28 may 2026",
          rightItalic: true,
        }),
        bullet("Instalé y realicé tendido de fibra óptica para infraestructura de telecomunicaciones."),
        bullet("Ejecuté cableado estructurado UTP y conexiones electrónicas."),
        bullet("Configuré equipos de red y routers."),

        splitLine({ left: "Sediam", right: "Colombia", leftBold: true, spacingBefore: 140 }),
        splitLine({
          left: "Desarrollador e Ingeniero de Ventas y Pruebas con Clientes",
          right: "18 feb 2024 – 25 dic 2024 (10 meses)",
          rightItalic: true,
        }),
        bullet(
          "Actué como enlace entre el equipo técnico y los clientes, presentando y validando el alcance de cada proyecto antes de su desarrollo."
        ),
        bullet(
          "Desarrollé funcionalidades full-stack para ScableFlow con Next.js y React, incluyendo un formulario de agendamiento de citas multi-paso y un panel administrativo de leads."
        ),
        bullet(
          "Diseñé el modelo de datos y las consultas en PostgreSQL mediante Prisma ORM para gestionar solicitudes de clientes y contenido del sitio."
        ),
        bullet(
          "Configuré y desplegué la aplicación en un servidor VPS, incluyendo acceso seguro por SSH, automatización del proceso de despliegue y configuración de correo corporativo sobre un dominio propio."
        ),
        bullet(
          "Apoyé en la creación de chatbots con n8n e integración de APIs externas para los productos de automatización de ScableFlow."
        ),

        // ---------- Projects ----------
        sectionHeading("Proyectos"),
        splitLine({ left: "ScableFlow — Plataforma de automatización e inteligencia artificial", right: "", leftBold: true, spacingBefore: 20 }),
        bullet(
          "Sitio web y panel de administración construidos con Next.js, React, Prisma y PostgreSQL; despliegue en servidor VPS propio."
        ),
        splitLine({ left: "Backups automáticos con Python", right: "", leftBold: true, spacingBefore: 100 }),
        bullet(
          "Script personal que comprime y respalda carpetas en un horario programado, con registro de logs y limpieza automática de copias antiguas."
        ),
        splitLine({ left: "Configuración y despliegue de VPS", right: "", leftBold: true, spacingBefore: 100 }),
        bullet(
          "Puesta a punto de un servidor desde cero: acceso SSH, dominio propio, registros DNS y flujo de despliegue repetible."
        ),

        // ---------- Skills ----------
        sectionHeading("Habilidades Técnicas"),
        new Paragraph({
          spacing: { before: 20, after: 40 },
          children: [
            new TextRun({ text: "Lenguajes: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({ text: "Java (básico), Python (intermedio)", font: FONT, size: BODY_SIZE }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Frameworks y Librerías: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({ text: "React (básico), Next.js (básico)", font: FONT, size: BODY_SIZE }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Bases de Datos: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({ text: "SQL (básico), Prisma ORM (básico)", font: FONT, size: BODY_SIZE }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Herramientas: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({ text: "Git", font: FONT, size: BODY_SIZE }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Automatización: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({
              text: "n8n para chatbots y flujos (básico), integración de APIs (básico)",
              font: FONT,
              size: BODY_SIZE,
            }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "APIs & Marketing Digital: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({
              text: "API de WhatsApp Business (básico), API de Instagram/Meta (básico), Meta Marketing API para landing pages (básico)",
              font: FONT,
              size: BODY_SIZE,
            }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Infraestructura: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({
              text: "administración de servidores VPS (intermedio), configuración de dominios y correo corporativo (intermedio)",
              font: FONT,
              size: BODY_SIZE,
            }),
          ],
        }),
        new Paragraph({
          spacing: { after: 40 },
          children: [
            new TextRun({ text: "Idiomas: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({ text: "Español (nativo), Inglés (B1)", font: FONT, size: BODY_SIZE }),
          ],
        }),
        new Paragraph({
          spacing: { after: 0 },
          children: [
            new TextRun({ text: "Habilidades blandas: ", bold: true, font: FONT, size: BODY_SIZE }),
            new TextRun({ text: "trabajo en equipo, atención y trato con clientes", font: FONT, size: BODY_SIZE }),
          ],
        }),
      ],
    },
  ],
});

Packer.toBuffer(doc).then((buffer) => {
  require("fs").writeFileSync("CV_Samuel_Gonzalez_Harvard.docx", buffer);
  console.log("done");
});
