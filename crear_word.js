const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, BorderStyle } = require("docx");
const fs = require("fs");

async function crearDocumento() {
  const doc = new Document({
    sections: [
      {
        properties: {},
        children: [
          // Título principal
          new Paragraph({
            children: [
              new TextRun({
                text: "Documento de Ejemplo",
                bold: true,
                size: 56, // 28pt
                color: "2E74B5",
                font: "Calibri",
              }),
            ],
            heading: HeadingLevel.TITLE,
            alignment: AlignmentType.CENTER,
            spacing: { after: 400 },
          }),

          // Subtítulo
          new Paragraph({
            children: [
              new TextRun({
                text: "Generado automáticamente con Node.js",
                italics: true,
                size: 28, // 14pt
                color: "808080",
                font: "Calibri",
              }),
            ],
            alignment: AlignmentType.CENTER,
            spacing: { after: 600 },
          }),

          // Línea separadora
          new Paragraph({
            border: {
              bottom: { color: "2E74B5", space: 1, style: BorderStyle.SINGLE, size: 6 },
            },
            spacing: { after: 400 },
          }),

          // Sección 1
          new Paragraph({
            children: [
              new TextRun({
                text: "1. Introducción",
                bold: true,
                size: 32, // 16pt
                color: "2E74B5",
                font: "Calibri",
              }),
            ],
            heading: HeadingLevel.HEADING_1,
            spacing: { before: 200, after: 200 },
          }),

          new Paragraph({
            children: [
              new TextRun({
                text: "Este es un documento Word (.docx) creado programáticamente usando la biblioteca ",
                size: 24,
                font: "Calibri",
              }),
              new TextRun({
                text: "docx",
                bold: true,
                italics: true,
                size: 24,
                font: "Calibri",
              }),
              new TextRun({
                text: " de Node.js. Puedo crear documentos con formato profesional incluyendo títulos, párrafos, listas, tablas y más.",
                size: 24,
                font: "Calibri",
              }),
            ],
            spacing: { after: 200 },
          }),

          // Sección 2
          new Paragraph({
            children: [
              new TextRun({
                text: "2. Capacidades",
                bold: true,
                size: 32,
                color: "2E74B5",
                font: "Calibri",
              }),
            ],
            heading: HeadingLevel.HEADING_1,
            spacing: { before: 200, after: 200 },
          }),

          new Paragraph({
            children: [
              new TextRun({
                text: "Puedo generar archivos Word con las siguientes características:",
                size: 24,
                font: "Calibri",
              }),
            ],
            spacing: { after: 100 },
          }),

          // Lista de viñetas
          ...[
            "Texto con formato: negrita, cursiva, subrayado, colores",
            "Títulos y subtítulos con diferentes niveles",
            "Listas numeradas y con viñetas",
            "Tablas con datos estructurados",
            "Imágenes y gráficos",
            "Encabezados y pies de página",
            "Múltiples secciones y páginas",
          ].map(
            (item) =>
              new Paragraph({
                children: [
                  new TextRun({
                    text: `  •  ${item}`,
                    size: 24,
                    font: "Calibri",
                  }),
                ],
                spacing: { after: 80 },
              })
          ),

          // Sección 3
          new Paragraph({
            children: [
              new TextRun({
                text: "3. Ejemplo de texto con formato",
                bold: true,
                size: 32,
                color: "2E74B5",
                font: "Calibri",
              }),
            ],
            heading: HeadingLevel.HEADING_1,
            spacing: { before: 300, after: 200 },
          }),

          new Paragraph({
            children: [
              new TextRun({
                text: "Este texto es normal. ",
                size: 24,
                font: "Calibri",
              }),
              new TextRun({
                text: "Este texto está en negrita. ",
                bold: true,
                size: 24,
                font: "Calibri",
              }),
              new TextRun({
                text: "Este texto está en cursiva. ",
                italics: true,
                size: 24,
                font: "Calibri",
              }),
              new TextRun({
                text: "Este texto está subrayado. ",
                underline: {},
                size: 24,
                font: "Calibri",
              }),
              new TextRun({
                text: "¡Y este está en rojo!",
                color: "FF0000",
                bold: true,
                size: 24,
                font: "Calibri",
              }),
            ],
            spacing: { after: 400 },
          }),

          // Pie del documento
          new Paragraph({
            border: {
              top: { color: "2E74B5", space: 1, style: BorderStyle.SINGLE, size: 6 },
            },
            spacing: { before: 400 },
          }),

          new Paragraph({
            children: [
              new TextRun({
                text: "📄 Documento generado el " + new Date().toLocaleDateString("es-ES", {
                  weekday: "long",
                  year: "numeric",
                  month: "long",
                  day: "numeric",
                }),
                size: 20,
                color: "808080",
                italics: true,
                font: "Calibri",
              }),
            ],
            alignment: AlignmentType.CENTER,
            spacing: { before: 200 },
          }),
        ],
      },
    ],
  });

  // Generar el archivo
  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync("/vercel/sandbox/documento_ejemplo.docx", buffer);
  console.log("✅ Archivo Word creado exitosamente: documento_ejemplo.docx");
  console.log(`📦 Tamaño: ${(buffer.length / 1024).toFixed(1)} KB`);
}

crearDocumento().catch(console.error);
