const { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType, Table, TableRow, TableCell, WidthType, BorderStyle, ImageRun } = require("docx");
const fs = require("fs");

async function crearDocumentoWord() {
  const doc = new Document({
    creator: "Claude AI",
    title: "Documento de Ejemplo",
    description: "Documento Word generado automáticamente",
    sections: [
      {
        properties: {},
        children: [
          // Título principal
          new Paragraph({
            heading: HeadingLevel.TITLE,
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({
                text: "Documento de Ejemplo",
                bold: true,
                size: 56,
                color: "2E74B5",
                font: "Calibri",
              }),
            ],
          }),

          // Espacio
          new Paragraph({ children: [] }),

          // Subtítulo
          new Paragraph({
            alignment: AlignmentType.CENTER,
            children: [
              new TextRun({
                text: "Generado automáticamente con Node.js",
                italics: true,
                size: 28,
                color: "808080",
                font: "Calibri",
              }),
            ],
          }),

          // Línea separadora (espacio)
          new Paragraph({ children: [] }),
          new Paragraph({ children: [] }),

          // Sección 1
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            children: [
              new TextRun({
                text: "1. Introducción",
                bold: true,
                size: 36,
                color: "2E74B5",
                font: "Calibri",
              }),
            ],
          }),

          new Paragraph({
            spacing: { after: 200 },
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
                text: " de Node.js. Puedo generar documentos con formato profesional incluyendo títulos, párrafos, tablas, listas y más.",
                size: 24,
                font: "Calibri",
              }),
            ],
          }),

          // Sección 2
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            children: [
              new TextRun({
                text: "2. Características disponibles",
                bold: true,
                size: 36,
                color: "2E74B5",
                font: "Calibri",
              }),
            ],
          }),

          new Paragraph({
            spacing: { after: 100 },
            children: [
              new TextRun({
                text: "Puedo crear documentos Word con las siguientes características:",
                size: 24,
                font: "Calibri",
              }),
            ],
          }),

          // Lista de características
          new Paragraph({
            bullet: { level: 0 },
            children: [
              new TextRun({ text: "Títulos y subtítulos con diferentes niveles", size: 24, font: "Calibri" }),
            ],
          }),
          new Paragraph({
            bullet: { level: 0 },
            children: [
              new TextRun({ text: "Texto en ", size: 24, font: "Calibri" }),
              new TextRun({ text: "negrita", bold: true, size: 24, font: "Calibri" }),
              new TextRun({ text: ", ", size: 24, font: "Calibri" }),
              new TextRun({ text: "cursiva", italics: true, size: 24, font: "Calibri" }),
              new TextRun({ text: " y ", size: 24, font: "Calibri" }),
              new TextRun({ text: "subrayado", underline: {}, size: 24, font: "Calibri" }),
            ],
          }),
          new Paragraph({
            bullet: { level: 0 },
            children: [
              new TextRun({ text: "Listas con viñetas y numeradas", size: 24, font: "Calibri" }),
            ],
          }),
          new Paragraph({
            bullet: { level: 0 },
            children: [
              new TextRun({ text: "Tablas con bordes y formato", size: 24, font: "Calibri" }),
            ],
          }),
          new Paragraph({
            bullet: { level: 0 },
            children: [
              new TextRun({ text: "Colores y fuentes personalizadas", size: 24, font: "Calibri" }),
            ],
          }),
          new Paragraph({
            bullet: { level: 0 },
            children: [
              new TextRun({ text: "Alineación de texto (izquierda, centro, derecha, justificado)", size: 24, font: "Calibri" }),
            ],
          }),

          // Espacio
          new Paragraph({ children: [] }),

          // Sección 3 - Tabla
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            children: [
              new TextRun({
                text: "3. Ejemplo de Tabla",
                bold: true,
                size: 36,
                color: "2E74B5",
                font: "Calibri",
              }),
            ],
          }),

          new Paragraph({
            spacing: { after: 200 },
            children: [
              new TextRun({
                text: "A continuación se muestra una tabla de ejemplo:",
                size: 24,
                font: "Calibri",
              }),
            ],
          }),

          // Tabla
          new Table({
            width: { size: 100, type: WidthType.PERCENTAGE },
            rows: [
              // Encabezado
              new TableRow({
                children: [
                  new TableCell({
                    width: { size: 33, type: WidthType.PERCENTAGE },
                    shading: { fill: "2E74B5" },
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [
                          new TextRun({ text: "Característica", bold: true, color: "FFFFFF", size: 24, font: "Calibri" }),
                        ],
                      }),
                    ],
                  }),
                  new TableCell({
                    width: { size: 33, type: WidthType.PERCENTAGE },
                    shading: { fill: "2E74B5" },
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [
                          new TextRun({ text: "Disponible", bold: true, color: "FFFFFF", size: 24, font: "Calibri" }),
                        ],
                      }),
                    ],
                  }),
                  new TableCell({
                    width: { size: 34, type: WidthType.PERCENTAGE },
                    shading: { fill: "2E74B5" },
                    children: [
                      new Paragraph({
                        alignment: AlignmentType.CENTER,
                        children: [
                          new TextRun({ text: "Notas", bold: true, color: "FFFFFF", size: 24, font: "Calibri" }),
                        ],
                      }),
                    ],
                  }),
                ],
              }),
              // Fila 1
              new TableRow({
                children: [
                  new TableCell({
                    children: [new Paragraph({ children: [new TextRun({ text: "Texto formateado", size: 22, font: "Calibri" })] })],
                  }),
                  new TableCell({
                    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "✅ Sí", size: 22, font: "Calibri" })] })],
                  }),
                  new TableCell({
                    children: [new Paragraph({ children: [new TextRun({ text: "Negrita, cursiva, subrayado, colores", size: 22, font: "Calibri" })] })],
                  }),
                ],
              }),
              // Fila 2
              new TableRow({
                children: [
                  new TableCell({
                    shading: { fill: "F2F2F2" },
                    children: [new Paragraph({ children: [new TextRun({ text: "Tablas", size: 22, font: "Calibri" })] })],
                  }),
                  new TableCell({
                    shading: { fill: "F2F2F2" },
                    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "✅ Sí", size: 22, font: "Calibri" })] })],
                  }),
                  new TableCell({
                    shading: { fill: "F2F2F2" },
                    children: [new Paragraph({ children: [new TextRun({ text: "Con bordes y colores de fondo", size: 22, font: "Calibri" })] })],
                  }),
                ],
              }),
              // Fila 3
              new TableRow({
                children: [
                  new TableCell({
                    children: [new Paragraph({ children: [new TextRun({ text: "Imágenes", size: 22, font: "Calibri" })] })],
                  }),
                  new TableCell({
                    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "✅ Sí", size: 22, font: "Calibri" })] })],
                  }),
                  new TableCell({
                    children: [new Paragraph({ children: [new TextRun({ text: "PNG, JPG, SVG", size: 22, font: "Calibri" })] })],
                  }),
                ],
              }),
              // Fila 4
              new TableRow({
                children: [
                  new TableCell({
                    shading: { fill: "F2F2F2" },
                    children: [new Paragraph({ children: [new TextRun({ text: "Encabezados/Pies", size: 22, font: "Calibri" })] })],
                  }),
                  new TableCell({
                    shading: { fill: "F2F2F2" },
                    children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ text: "✅ Sí", size: 22, font: "Calibri" })] })],
                  }),
                  new TableCell({
                    shading: { fill: "F2F2F2" },
                    children: [new Paragraph({ children: [new TextRun({ text: "Headers y Footers personalizados", size: 22, font: "Calibri" })] })],
                  }),
                ],
              }),
            ],
          }),

          // Espacio
          new Paragraph({ children: [] }),

          // Sección 4
          new Paragraph({
            heading: HeadingLevel.HEADING_1,
            children: [
              new TextRun({
                text: "4. Conclusión",
                bold: true,
                size: 36,
                color: "2E74B5",
                font: "Calibri",
              }),
            ],
          }),

          new Paragraph({
            spacing: { after: 200 },
            alignment: AlignmentType.JUSTIFIED,
            children: [
              new TextRun({
                text: "Como puedes ver, es posible crear documentos Word completos y con formato profesional directamente desde el código. Si necesitas generar reportes, informes, cartas o cualquier tipo de documento, puedo ayudarte a crearlo con el contenido y formato que necesites.",
                size: 24,
                font: "Calibri",
              }),
            ],
          }),

          // Nota final
          new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: { before: 400 },
            children: [
              new TextRun({
                text: "— Documento generado por Claude AI —",
                italics: true,
                size: 20,
                color: "999999",
                font: "Calibri",
              }),
            ],
          }),
        ],
      },
    ],
  });

  // Generar el archivo
  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync("documento-ejemplo.docx", buffer);
  console.log("✅ Archivo Word creado exitosamente: documento-ejemplo.docx");

  // Mostrar info del archivo
  const stats = fs.statSync("documento-ejemplo.docx");
  console.log(`📄 Tamaño: ${(stats.size / 1024).toFixed(2)} KB`);
  console.log(`📅 Fecha de creación: ${stats.birthtime.toLocaleString()}`);
}

crearDocumentoWord().catch(console.error);
