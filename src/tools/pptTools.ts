import { Type } from "@google/genai";
import { AgentTool } from "./types";

interface SlideSummary {
  slideNumber: number;
  slideId: string;
  shapes: {
    shapeIndex: number;
    id: string;
    name: string;
    left: number;
    top: number;
    width: number;
    height: number;
    text: string;
  }[];
}

export const pptTools: AgentTool[] = [
  {
    label: "Inspeccionando presentación de PowerPoint",
    declaration: {
      name: "ppt_get_presentation_context",
      description:
        "Lee todas las diapositivas de la presentación de PowerPoint, cuál está seleccionada actualmente y los cuadros de texto/formas que contiene cada diapositiva.",
      parameters: {
        type: Type.OBJECT,
        properties: {},
      },
    },
    execute: async () => {
      return await PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load("items/id");

        let selectedIds: string[] = [];
        try {
          const selectedSlides = context.presentation.getSelectedSlides();
          selectedSlides.load("items/id");
          await context.sync();
          selectedIds = selectedSlides.items.map((s) => s.id);
        } catch {
          await context.sync();
        }

        for (const slide of slides.items) {
          slide.shapes.load(["items/id", "items/name", "items/left", "items/top", "items/width", "items/height"]);
        }
        await context.sync();

        const summaries: SlideSummary[] = [];

        for (let sIdx = 0; sIdx < slides.items.length; sIdx++) {
          const slide = slides.items[sIdx];
          const shapeSummaries: SlideSummary["shapes"] = [];

          for (let shIdx = 0; shIdx < slide.shapes.items.length; shIdx++) {
            const shape = slide.shapes.items[shIdx];
            let shapeText = "";
            try {
              shape.textFrame.textRange.load("text");
              await context.sync();
              shapeText = shape.textFrame.textRange.text || "";
            } catch {
              // Non-text shape (image, connector, group without textFrame)
            }

            shapeSummaries.push({
              shapeIndex: shIdx,
              id: shape.id,
              name: shape.name,
              left: Math.round(shape.left),
              top: Math.round(shape.top),
              width: Math.round(shape.width),
              height: Math.round(shape.height),
              text: shapeText,
            });
          }

          summaries.push({
            slideNumber: sIdx + 1,
            slideId: slide.id,
            shapes: shapeSummaries,
          });
        }

        const selectedSlideNumbers = summaries
          .filter((s) => selectedIds.includes(s.slideId))
          .map((s) => s.slideNumber);

        return {
          totalSlides: summaries.length,
          selectedSlideNumbers,
          canvasDimensionsPoints: { width: 960, height: 540 },
          slides: summaries,
        };
      });
    },
  },

  {
    label: "Creando diapositiva diseñada en PowerPoint",
    declaration: {
      name: "ppt_create_designed_slide",
      description:
        "Crea una nueva diapositiva con diseño visual moderno (colores, tarjetas, jerarquía tipográfica limpia sobre lienzo panorámico 960x540 pt). Soporta plantillas: 'title_cover', 'title_and_bullets', 'two_columns', 'kpi_cards' y 'section_header'.",
      parameters: {
        type: Type.OBJECT,
        properties: {
          layout: {
            type: Type.STRING,
            description:
              "Diseño de la diapositiva: 'title_cover' (portada), 'title_and_bullets' (título y puntos clave), 'two_columns' (comparativa 2 tarjetas), 'kpi_cards' (tarjetas de métricas/KPIs) o 'section_header' (divisor de sección).",
          },
          title: {
            type: Type.STRING,
            description: "Título principal de la diapositiva.",
          },
          subtitle: {
            type: Type.STRING,
            description: "Subtítulo o descripción breve (útil en portada, divisor o encabezado).",
          },
          accentColor: {
            type: Type.STRING,
            description: "Color hexadecimal principal de acento (por defecto '#1E40AF').",
          },
          darkTheme: {
            type: Type.BOOLEAN,
            description: "Si es true usa fondo oscuro elegante ('#0F172A'); por defecto true en portadas y false en contenido.",
          },
          bullets: {
            type: Type.ARRAY,
            description: "Lista de puntos clave para 'title_and_bullets'.",
            items: { type: Type.STRING },
          },
          leftColumnTitle: {
            type: Type.STRING,
            description: "Título de la tarjeta izquierda cuando layout='two_columns'.",
          },
          leftColumnItems: {
            type: Type.ARRAY,
            description: "Puntos de la tarjeta izquierda cuando layout='two_columns'.",
            items: { type: Type.STRING },
          },
          rightColumnTitle: {
            type: Type.STRING,
            description: "Título de la tarjeta derecha cuando layout='two_columns'.",
          },
          rightColumnItems: {
            type: Type.ARRAY,
            description: "Puntos de la tarjeta derecha cuando layout='two_columns'.",
            items: { type: Type.STRING },
          },
          kpis: {
            type: Type.ARRAY,
            description:
              "Lista de 2 a 4 indicadores para layout='kpi_cards', cada uno con formato 'VALOR | ETIQUETA | DETALLE' (ej. '+42% | Crecimiento Anual | Superando meta Q4').",
            items: { type: Type.STRING },
          },
        },
        required: ["layout", "title"],
      },
    },
    execute: async ({
      layout,
      title,
      subtitle = "",
      accentColor = "#2563EB",
      darkTheme,
      bullets = [],
      leftColumnTitle = "Columna 1",
      leftColumnItems = [],
      rightColumnTitle = "Columna 2",
      rightColumnItems = [],
      kpis = [],
    }) => {
      return await PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.add();
        slides.load("items");
        await context.sync();

        const newSlide = slides.items[slides.items.length - 1];
        newSlide.shapes.load("items");
        await context.sync();

        // Remove default empty placeholder boxes from the newly added slide so our custom layout is clean
        for (const placeholder of newSlide.shapes.items) {
          placeholder.delete();
        }
        await context.sync();

        const shapes = newSlide.shapes;
        const isDark =
          typeof darkTheme === "boolean"
            ? darkTheme
            : layout === "title_cover" || layout === "section_header";

        const bgHex = isDark ? "#0F172A" : "#F8FAFC";
        const cardHex = isDark ? "#1E293B" : "#FFFFFF";
        const primaryTextHex = isDark ? "#F8FAFC" : "#0F172A";
        const mutedTextHex = isDark ? "#CBD5E1" : "#475569";

        // Full-slide background rectangle (960x540)
        const bg = shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
          left: 0,
          top: 0,
          width: 960,
          height: 540,
        });
        bg.fill.setSolidColor(bgHex);
        bg.lineFormat.visible = false;

        if (layout === "title_cover" || layout === "section_header") {
          // Decorative accent bar on left
          const accentBar = shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
            left: 64,
            top: 155,
            width: 10,
            height: 190,
          });
          accentBar.fill.setSolidColor(accentColor);
          accentBar.lineFormat.visible = false;

          const titleBox = shapes.addTextBox(title, {
            left: 96,
            top: 155,
            width: 790,
            height: 130,
          });
          titleBox.textFrame.textRange.font.name = "Segoe UI";
          titleBox.textFrame.textRange.font.size = layout === "title_cover" ? 42 : 38;
          titleBox.textFrame.textRange.font.bold = true;
          titleBox.textFrame.textRange.font.color = primaryTextHex;

          if (subtitle) {
            const subBox = shapes.addTextBox(subtitle, {
              left: 96,
              top: 295,
              width: 760,
              height: 80,
            });
            subBox.textFrame.textRange.font.name = "Segoe UI";
            subBox.textFrame.textRange.font.size = 20;
            subBox.textFrame.textRange.font.color = mutedTextHex;
          }
        } else {
          // Top accent strip
          const topStrip = shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
            left: 0,
            top: 0,
            width: 960,
            height: 8,
          });
          topStrip.fill.setSolidColor(accentColor);
          topStrip.lineFormat.visible = false;

          // Header title
          const headerBox = shapes.addTextBox(title, {
            left: 52,
            top: 34,
            width: 856,
            height: 54,
          });
          headerBox.textFrame.textRange.font.name = "Segoe UI";
          headerBox.textFrame.textRange.font.size = 28;
          headerBox.textFrame.textRange.font.bold = true;
          headerBox.textFrame.textRange.font.color = primaryTextHex;

          if (subtitle) {
            const subHeader = shapes.addTextBox(subtitle, {
              left: 52,
              top: 86,
              width: 856,
              height: 32,
            });
            subHeader.textFrame.textRange.font.name = "Segoe UI";
            subHeader.textFrame.textRange.font.size = 15;
            subHeader.textFrame.textRange.font.color = mutedTextHex;
          }

          const contentTop = subtitle ? 132 : 108;

          if (layout === "title_and_bullets") {
            const card = shapes.addGeometricShape(PowerPoint.GeometricShapeType.roundRectangle, {
              left: 52,
              top: contentTop,
              width: 856,
              height: 500 - contentTop,
            });
            card.fill.setSolidColor(cardHex);
            card.lineFormat.color = isDark ? "#334155" : "#E2E8F0";

            const formattedBullets = (bullets.length > 0 ? bullets : ["Contenido principal"])
              .map((b: string) => `•  ${String(b).replace(/^[•\-*]\s*/, "")}`)
              .join("\n\n");

            const bodyBox = shapes.addTextBox(formattedBullets, {
              left: 78,
              top: contentTop + 24,
              width: 804,
              height: 452 - contentTop,
            });
            bodyBox.textFrame.textRange.font.name = "Segoe UI";
            bodyBox.textFrame.textRange.font.size = 18;
            bodyBox.textFrame.textRange.font.color = primaryTextHex;
          } else if (layout === "two_columns") {
            const colWidth = 414;
            const colHeight = 500 - contentTop;

            const renderColumn = (colLeft: number, colTitle: string, items: string[]) => {
              const card = shapes.addGeometricShape(PowerPoint.GeometricShapeType.roundRectangle, {
                left: colLeft,
                top: contentTop,
                width: colWidth,
                height: colHeight,
              });
              card.fill.setSolidColor(cardHex);
              card.lineFormat.color = isDark ? "#334155" : "#E2E8F0";

              const colHeader = shapes.addTextBox(colTitle, {
                left: colLeft + 24,
                top: contentTop + 18,
                width: colWidth - 48,
                height: 38,
              });
              colHeader.textFrame.textRange.font.name = "Segoe UI";
              colHeader.textFrame.textRange.font.size = 20;
              colHeader.textFrame.textRange.font.bold = true;
              colHeader.textFrame.textRange.font.color = accentColor;

              const listText = items
                .map((it: string) => `•  ${String(it).replace(/^[•\-*]\s*/, "")}`)
                .join("\n\n");
              if (listText) {
                const colBody = shapes.addTextBox(listText, {
                  left: colLeft + 24,
                  top: contentTop + 64,
                  width: colWidth - 48,
                  height: colHeight - 82,
                });
                colBody.textFrame.textRange.font.name = "Segoe UI";
                colBody.textFrame.textRange.font.size = 16;
                colBody.textFrame.textRange.font.color = primaryTextHex;
              }
            };

            renderColumn(52, leftColumnTitle, leftColumnItems);
            renderColumn(494, rightColumnTitle, rightColumnItems);
          } else if (layout === "kpi_cards") {
            const parsedKpis = (kpis.length > 0 ? kpis : ["100% | Meta | Indicador clave"]).slice(
              0,
              4
            );
            const count = parsedKpis.length;
            const gap = 20;
            const totalW = 856;
            const cardW = Math.floor((totalW - gap * (count - 1)) / count);
            const cardH = 260;
            const cardTop = contentTop + 30;

            parsedKpis.forEach((raw: string, idx: number) => {
              const parts = String(raw).split("|").map((s) => s.trim());
              const val = parts[0] || "—";
              const lbl = parts[1] || "";
              const desc = parts[2] || "";
              const x = 52 + idx * (cardW + gap);

              const card = shapes.addGeometricShape(PowerPoint.GeometricShapeType.roundRectangle, {
                left: x,
                top: cardTop,
                width: cardW,
                height: cardH,
              });
              card.fill.setSolidColor(cardHex);
              card.lineFormat.color = isDark ? "#334155" : "#E2E8F0";

              const valBox = shapes.addTextBox(val, {
                left: x + 18,
                top: cardTop + 30,
                width: cardW - 36,
                height: 75,
              });
              valBox.textFrame.textRange.font.name = "Segoe UI";
              valBox.textFrame.textRange.font.size = count <= 3 ? 40 : 34;
              valBox.textFrame.textRange.font.bold = true;
              valBox.textFrame.textRange.font.color = accentColor;

              if (lbl) {
                const lblBox = shapes.addTextBox(lbl, {
                  left: x + 18,
                  top: cardTop + 115,
                  width: cardW - 36,
                  height: 45,
                });
                lblBox.textFrame.textRange.font.name = "Segoe UI";
                lblBox.textFrame.textRange.font.size = 18;
                lblBox.textFrame.textRange.font.bold = true;
                lblBox.textFrame.textRange.font.color = primaryTextHex;
              }

              if (desc) {
                const descBox = shapes.addTextBox(desc, {
                  left: x + 18,
                  top: cardTop + 168,
                  width: cardW - 36,
                  height: 72,
                });
                descBox.textFrame.textRange.font.name = "Segoe UI";
                descBox.textFrame.textRange.font.size = 14;
                descBox.textFrame.textRange.font.color = mutedTextHex;
              }
            });
          }
        }

        await context.sync();
        return {
          success: true,
          slideNumber: slides.items.length,
          layout,
          title,
        };
      });
    },
  },

  {
    label: "Agregando elemento a diapositiva de PowerPoint",
    declaration: {
      name: "ppt_add_shape_or_textbox",
      description:
        "Agrega un cuadro de texto o forma geométrica personalizada en una diapositiva específica (lienzo 960x540 puntos).",
      parameters: {
        type: Type.OBJECT,
        properties: {
          slideNumber: {
            type: Type.NUMBER,
            description: "Número de diapositiva (1 para la primera).",
          },
          shapeType: {
            type: Type.STRING,
            description: "'TextBox', 'Rectangle', 'RoundRectangle', 'Ellipse' o 'RightArrow'.",
          },
          text: {
            type: Type.STRING,
            description: "Texto opcional dentro del cuadro o forma.",
          },
          left: { type: Type.NUMBER, description: "Posición X en puntos (0 a 960)." },
          top: { type: Type.NUMBER, description: "Posición Y en puntos (0 a 540)." },
          width: { type: Type.NUMBER, description: "Ancho en puntos." },
          height: { type: Type.NUMBER, description: "Alto en puntos." },
          fillColor: { type: Type.STRING, description: "Color hexadecimal de relleno, ej. '#DBEAFE'." },
          fontColor: { type: Type.STRING, description: "Color hexadecimal de texto, ej. '#1E293B'." },
          fontSize: { type: Type.NUMBER, description: "Tamaño de fuente en puntos." },
          bold: { type: Type.BOOLEAN, description: "Texto en negrita." },
        },
        required: ["slideNumber", "shapeType", "left", "top", "width", "height"],
      },
    },
    execute: async ({
      slideNumber,
      shapeType,
      text = "",
      left,
      top,
      width,
      height,
      fillColor,
      fontColor = "#0F172A",
      fontSize = 18,
      bold = false,
    }) => {
      return await PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load("items");
        await context.sync();

        const idx = Math.max(0, Math.min(slides.items.length - 1, Number(slideNumber) - 1));
        const slide = slides.items[idx];

        let shape: PowerPoint.Shape;
        if (shapeType === "TextBox") {
          shape = slide.shapes.addTextBox(text, { left, top, width, height });
        } else {
          const geoMap: Record<string, PowerPoint.GeometricShapeType> = {
            Rectangle: PowerPoint.GeometricShapeType.rectangle,
            RoundRectangle: PowerPoint.GeometricShapeType.roundRectangle,
            Ellipse: PowerPoint.GeometricShapeType.ellipse,
            RightArrow: PowerPoint.GeometricShapeType.rightArrow,
          };
          shape = slide.shapes.addGeometricShape(
            geoMap[shapeType] || PowerPoint.GeometricShapeType.roundRectangle,
            { left, top, width, height }
          );
          if (fillColor) shape.fill.setSolidColor(fillColor);
          shape.lineFormat.visible = false;
          if (text) shape.textFrame.textRange.text = text;
        }

        if (text) {
          shape.textFrame.textRange.font.name = "Segoe UI";
          shape.textFrame.textRange.font.size = fontSize;
          shape.textFrame.textRange.font.color = fontColor;
          shape.textFrame.textRange.font.bold = bold;
        }

        await context.sync();
        return { success: true, slideNumber: idx + 1, shapeType };
      });
    },
  },

  {
    label: "Editando texto de diapositiva en PowerPoint",
    declaration: {
      name: "ppt_update_shape_text",
      description:
        "Modifica el texto o estilo de un cuadro/forma existente en una diapositiva usando su slideNumber (1-based) y shapeIndex obtenidos con ppt_get_presentation_context.",
      parameters: {
        type: Type.OBJECT,
        properties: {
          slideNumber: {
            type: Type.NUMBER,
            description: "Número de diapositiva (1 para la primera).",
          },
          shapeIndex: {
            type: Type.NUMBER,
            description: "Índice 0-based de la forma dentro de la diapositiva.",
          },
          newText: {
            type: Type.STRING,
            description: "Nuevo contenido de texto para esa forma.",
          },
          fontSize: {
            type: Type.NUMBER,
            description: "Tamaño de fuente opcional.",
          },
          fontColor: {
            type: Type.STRING,
            description: "Color hexadecimal opcional.",
          },
          bold: {
            type: Type.BOOLEAN,
            description: "Negrita opcional.",
          },
        },
        required: ["slideNumber", "shapeIndex", "newText"],
      },
    },
    execute: async ({ slideNumber, shapeIndex, newText, fontSize, fontColor, bold }) => {
      return await PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load("items");
        await context.sync();

        const sIdx = Number(slideNumber) - 1;
        if (sIdx < 0 || sIdx >= slides.items.length) {
          return { error: `La diapositiva ${slideNumber} no existe.` };
        }

        const slide = slides.items[sIdx];
        slide.shapes.load("items");
        await context.sync();

        const shIdx = Number(shapeIndex);
        if (shIdx < 0 || shIdx >= slide.shapes.items.length) {
          return { error: `El índice de forma ${shapeIndex} no existe en la diapositiva ${slideNumber}.` };
        }

        const shape = slide.shapes.items[shIdx];
        shape.textFrame.textRange.text = newText;
        if (typeof fontSize === "number") shape.textFrame.textRange.font.size = fontSize;
        if (fontColor) shape.textFrame.textRange.font.color = fontColor;
        if (typeof bold === "boolean") shape.textFrame.textRange.font.bold = bold;

        await context.sync();
        return { success: true, slideNumber, shapeIndex };
      });
    },
  },

  {
    label: "Eliminando diapositiva en PowerPoint",
    declaration: {
      name: "ppt_delete_slide",
      description:
        "Elimina una diapositiva por su número (1-based). Útil por ejemplo para borrar una primera diapositiva vacía tras generar una presentación nueva.",
      parameters: {
        type: Type.OBJECT,
        properties: {
          slideNumber: {
            type: Type.NUMBER,
            description: "Número de diapositiva a eliminar (1 para la primera).",
          },
        },
        required: ["slideNumber"],
      },
    },
    execute: async ({ slideNumber }) => {
      return await PowerPoint.run(async (context) => {
        const slides = context.presentation.slides;
        slides.load("items");
        await context.sync();

        const idx = Number(slideNumber) - 1;
        if (idx < 0 || idx >= slides.items.length) {
          return { error: `La diapositiva ${slideNumber} no existe.` };
        }
        slides.items[idx].delete();
        await context.sync();
        return { success: true, deletedSlide: slideNumber };
      });
    },
  },
];
