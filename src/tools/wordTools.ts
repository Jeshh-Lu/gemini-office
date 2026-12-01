import { Type } from "@google/genai";
import { AgentTool } from "./types";

export const wordTools: AgentTool[] = [
  {
    label: "Leyendo documento de Word",
    declaration: {
      name: "word_get_document_context",
      description:
        "Obtiene el texto actualmente seleccionado por el usuario y el contenido general del documento de Word.",
      parameters: {
        type: Type.OBJECT,
        properties: {},
      },
    },
    execute: async () => {
      return await Word.run(async (context) => {
        const selection = context.document.getSelection();
        selection.load("text");

        const body = context.document.body;
        body.load("text");

        const paragraphs = body.paragraphs;
        paragraphs.load(["items/text", "items/style"]);

        const tables = body.tables;
        tables.load("items/rowCount");

        await context.sync();

        const headings = paragraphs.items
          .filter((p) => p.text.trim().length > 0 && /Heading|Título|Title/i.test(p.style || ""))
          .slice(0, 30)
          .map((p) => ({ style: p.style, text: p.text.trim() }));

        const fullText = body.text || "";
        return {
          selectedText: selection.text || "",
          paragraphCount: paragraphs.items.length,
          tableCount: tables.items.length,
          headingsOutline: headings,
          documentText: fullText.length > 15000 ? fullText.slice(0, 15000) + "\n...[truncado]" : fullText,
        };
      });
    },
  },

  {
    label: "Insertando contenido enriquecido en Word",
    declaration: {
      name: "word_insert_html",
      description:
        "Inserta contenido enriquecido con formato en Word usando HTML limpio (soporta <h1>, <h2>, <h3>, <p>, <strong>, <em>, <ul>, <ol>, <li>, <table>, <blockquote> y estilos inline básicos). Ideal para redactar documentos completos, informes, contratos o secciones bien estructuradas.",
      parameters: {
        type: Type.OBJECT,
        properties: {
          html: {
            type: Type.STRING,
            description: "Código HTML limpio con el contenido estructurado que se insertará en Word.",
          },
          location: {
            type: Type.STRING,
            description:
              "Dónde insertar: 'End' (al final del documento), 'Start' (al inicio), 'ReplaceSelection' (reemplaza lo seleccionado) o 'AfterSelection' (después del cursor/selección).",
          },
        },
        required: ["html"],
      },
    },
    execute: async ({ html, location = "End" }) => {
      return await Word.run(async (context) => {
        if (location === "ReplaceSelection") {
          const sel = context.document.getSelection();
          sel.insertHtml(html, Word.InsertLocation.replace);
        } else if (location === "AfterSelection") {
          const sel = context.document.getSelection();
          sel.insertHtml(html, Word.InsertLocation.after);
        } else if (location === "Start") {
          context.document.body.insertHtml(html, Word.InsertLocation.start);
        } else {
          context.document.body.insertHtml(html, Word.InsertLocation.end);
        }

        await context.sync();
        return { success: true, location };
      });
    },
  },

  {
    label: "Reemplazando texto seleccionado en Word",
    declaration: {
      name: "word_replace_selection",
      description:
        "Reemplaza el texto seleccionado actualmente en Word por un nuevo texto o HTML enriquecido (ideal para mejorar redacción, resumir, expandir o traducir la selección).",
      parameters: {
        type: Type.OBJECT,
        properties: {
          newContent: {
            type: Type.STRING,
            description: "Nuevo texto o fragmento HTML para reemplazar la selección actual.",
          },
          isHtml: {
            type: Type.BOOLEAN,
            description: "Si es true interpreta newContent como HTML enriquecido; si es false como texto plano.",
          },
        },
        required: ["newContent"],
      },
    },
    execute: async ({ newContent, isHtml = false }) => {
      return await Word.run(async (context) => {
        const selection = context.document.getSelection();
        if (isHtml) {
          selection.insertHtml(newContent, Word.InsertLocation.replace);
        } else {
          selection.insertText(newContent, Word.InsertLocation.replace);
        }
        await context.sync();
        return { success: true };
      });
    },
  },

  {
    label: "Buscando y editando texto en Word",
    declaration: {
      name: "word_find_and_replace",
      description:
        "Busca un texto exacto en todo el documento de Word y opcionalmente lo reemplaza o le aplica formato (negrita, resaltado, color de texto).",
      parameters: {
        type: Type.OBJECT,
        properties: {
          searchText: {
            type: Type.STRING,
            description: "Texto a buscar en el documento (máximo 250 caracteres).",
          },
          replaceText: {
            type: Type.STRING,
            description: "Texto nuevo por el cual reemplazar cada coincidencia (opcional si solo se quiere resaltar).",
          },
          matchCase: {
            type: Type.BOOLEAN,
            description: "Distinguir mayúsculas y minúsculas (por defecto false).",
          },
          highlightColor: {
            type: Type.STRING,
            description: "Color opcional de resaltado, ej. 'Yellow', 'Turquoise', 'Pink' o 'BrightGreen'.",
          },
          fontColor: {
            type: Type.STRING,
            description: "Color hexadecimal de fuente opcional, ej. '#1D4ED8'.",
          },
          bold: {
            type: Type.BOOLEAN,
            description: "Aplicar negrita a las coincidencias.",
          },
        },
        required: ["searchText"],
      },
    },
    execute: async ({
      searchText,
      replaceText,
      matchCase = false,
      highlightColor,
      fontColor,
      bold,
    }) => {
      return await Word.run(async (context) => {
        const results = context.document.body.search(searchText, {
          matchCase,
          matchWholeWord: false,
        });
        results.load("items");
        await context.sync();

        for (const item of results.items) {
          if (typeof replaceText === "string") {
            item.insertText(replaceText, Word.InsertLocation.replace);
          }
          if (highlightColor) item.font.highlightColor = highlightColor;
          if (fontColor) item.font.color = fontColor;
          if (typeof bold === "boolean") item.font.bold = bold;
        }

        await context.sync();
        return {
          success: true,
          matchesFound: results.items.length,
        };
      });
    },
  },

  {
    label: "Insertando tabla en Word",
    declaration: {
      name: "word_insert_table",
      description:
        "Inserta una tabla nativa estilizada en el documento de Word con fila de encabezado resaltada.",
      parameters: {
        type: Type.OBJECT,
        properties: {
          rows: {
            type: Type.ARRAY,
            description:
              "Matriz 2D de textos donde la primera fila corresponde a los encabezados de la tabla.",
            items: {
              type: Type.ARRAY,
              items: { type: Type.STRING },
            },
          },
          headerColor: {
            type: Type.STRING,
            description: "Color hexadecimal para el encabezado (por defecto '#1E3A8A').",
          },
          location: {
            type: Type.STRING,
            description: "'End' (al final del documento) o 'AfterSelection' (después del cursor).",
          },
        },
        required: ["rows"],
      },
    },
    execute: async ({ rows, headerColor = "#1E3A8A", location = "End" }) => {
      if (!Array.isArray(rows) || rows.length === 0) {
        return { error: "Se requiere al menos una fila para crear la tabla." };
      }

      return await Word.run(async (context) => {
        const colCount = Math.max(...rows.map((r: string[]) => r.length));
        const normalized = rows.map((r: string[]) => {
          const arr = Array.from({ length: colCount }, (_, i) => String(r[i] ?? ""));
          return arr;
        });

        const table =
          location === "AfterSelection"
            ? context.document
                .getSelection()
                .insertTable(normalized.length, colCount, Word.InsertLocation.after, normalized)
            : context.document.body.insertTable(
                normalized.length,
                colCount,
                Word.InsertLocation.end,
                normalized
              );

        const headerRow = table.rows.getFirst();
        headerRow.shadingColor = headerColor;
        headerRow.font.color = "#FFFFFF";
        headerRow.font.bold = true;

        await context.sync();
        return {
          success: true,
          rowCount: normalized.length,
          columnCount: colCount,
        };
      });
    },
  },

  {
    label: "Limpiando documento de Word",
    declaration: {
      name: "word_clear_document",
      description:
        "Borra todo el contenido del documento de Word. Úsalo únicamente cuando el usuario pida explícitamente reemplazar o rehacer todo el documento desde cero.",
      parameters: {
        type: Type.OBJECT,
        properties: {},
      },
    },
    execute: async () => {
      return await Word.run(async (context) => {
        context.document.body.clear();
        await context.sync();
        return { success: true };
      });
    },
  },
];
