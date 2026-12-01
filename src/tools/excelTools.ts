import { Type } from "@google/genai";
import { AgentTool } from "./types";

function extractTopLeftCell(address: string): string {
  const cleaned = address.includes("!") ? address.split("!")[1] : address;
  const firstPart = cleaned.split(":")[0].trim();
  return firstPart || "A1";
}

function normalizeCellValue(val: any): string | number | boolean {
  if (val === null || val === undefined) return "";
  if (typeof val === "number" || typeof val === "boolean") return val;
  const str = String(val);
  if (str.startsWith("=")) return str;
  // Convert pure numeric strings into real numbers unless leading zero (like codes "0012")
  if (/^-?(0|[1-9]\d*)(\.\d+)?$/.test(str.trim())) {
    const num = Number(str.trim());
    if (!Number.isNaN(num)) return num;
  }
  return str;
}

export const excelTools: AgentTool[] = [
  {
    label: "Inspeccionando libro de Excel",
    declaration: {
      name: "excel_get_workbook_context",
      description:
        "Obtiene el contexto actual del libro de Excel: lista de hojas, hoja activa, rango seleccionado actualmente, tablas existentes y vista previa de los datos de la hoja activa.",
      parameters: {
        type: Type.OBJECT,
        properties: {},
      },
    },
    execute: async () => {
      return await Excel.run(async (context) => {
        const sheets = context.workbook.worksheets;
        sheets.load("items/name");

        const activeSheet = context.workbook.worksheets.getActiveWorksheet();
        activeSheet.load("name");

        const selection = context.workbook.getSelectedRange();
        selection.load(["address", "values", "formulas", "rowCount", "columnCount"]);

        const tables = activeSheet.tables;
        tables.load("items/name");

        const charts = activeSheet.charts;
        charts.load("items/name");

        const usedRange = activeSheet.getUsedRangeOrNullObject(true);
        usedRange.load(["address", "rowCount", "columnCount", "values"]);

        await context.sync();

        const previewRows = usedRange.isNullObject
          ? []
          : (usedRange.values || []).slice(0, 35).map((row) => row.slice(0, 18));

        const selectionPreview = (selection.values || [])
          .slice(0, 25)
          .map((row) => row.slice(0, 15));

        return {
          activeSheet: activeSheet.name,
          worksheets: sheets.items.map((s) => s.name),
          selectedRange: {
            address: selection.address,
            rowCount: selection.rowCount,
            columnCount: selection.columnCount,
            valuesPreview: selectionPreview,
          },
          usedRange: usedRange.isNullObject
            ? { empty: true }
            : {
                address: usedRange.address,
                rowCount: usedRange.rowCount,
                columnCount: usedRange.columnCount,
                preview: previewRows,
              },
          tablesInActiveSheet: tables.items.map((t) => t.name),
          chartsInActiveSheet: charts.items.map((c) => c.name),
        };
      });
    },
  },

  {
    label: "Leyendo celdas de Excel",
    declaration: {
      name: "excel_read_range",
      description:
        "Lee los valores y fórmulas de un rango específico de Excel (por ejemplo 'A1:G30').",
      parameters: {
        type: Type.OBJECT,
        properties: {
          address: {
            type: Type.STRING,
            description: "Dirección del rango a leer, por ejemplo 'A1:F25'.",
          },
          sheetName: {
            type: Type.STRING,
            description: "Nombre opcional de la hoja. Si se omite usa la hoja activa.",
          },
        },
        required: ["address"],
      },
    },
    execute: async ({ address, sheetName }) => {
      return await Excel.run(async (context) => {
        const sheet = sheetName
          ? context.workbook.worksheets.getItem(sheetName)
          : context.workbook.worksheets.getActiveWorksheet();
        const range = sheet.getRange(address);
        range.load(["address", "values", "formulas", "rowCount", "columnCount"]);
        await context.sync();

        return {
          address: range.address,
          rowCount: range.rowCount,
          columnCount: range.columnCount,
          values: range.values,
          formulas: range.formulas,
        };
      });
    },
  },

  {
    label: "Escribiendo datos y fórmulas en Excel",
    declaration: {
      name: "excel_write_range",
      description:
        "Escribe una matriz 2D de valores o fórmulas en Excel comenzando desde la celda inicial indicada. IMPORTANTE: Escribe siempre las fórmulas en inglés estándar de Excel (ej. '=SUM(B2:B10)', '=AVERAGE(C2:C10)', '=IF(A2>100,\"Alto\",\"Bajo\")', '=XLOOKUP(...)'); Excel las traducirá automáticamente al idioma del usuario.",
      parameters: {
        type: Type.OBJECT,
        properties: {
          startCell: {
            type: Type.STRING,
            description: "Celda superior izquierda donde iniciar la escritura, ej. 'A1' o 'B3'.",
          },
          rows: {
            type: Type.ARRAY,
            description:
              "Matriz 2D (filas de columnas) con textos, números o fórmulas que empiezan con '='.",
            items: {
              type: Type.ARRAY,
              items: {
                type: Type.STRING,
              },
            },
          },
          sheetName: {
            type: Type.STRING,
            description: "Nombre opcional de la hoja. Si se omite usa la hoja activa.",
          },
          autoFit: {
            type: Type.BOOLEAN,
            description: "Ajustar automáticamente el ancho de las columnas al terminar (por defecto true).",
          },
        },
        required: ["startCell", "rows"],
      },
    },
    execute: async ({ startCell, rows, sheetName, autoFit = true }) => {
      if (!Array.isArray(rows) || rows.length === 0) {
        return { error: "El parámetro 'rows' debe contener al menos una fila." };
      }

      return await Excel.run(async (context) => {
        const sheet = sheetName
          ? context.workbook.worksheets.getItem(sheetName)
          : context.workbook.worksheets.getActiveWorksheet();

        const maxCols = Math.max(...rows.map((r: any[]) => (Array.isArray(r) ? r.length : 1)));
        const normalizedMatrix = rows.map((r: any[]) => {
          const rowArr = Array.isArray(r) ? r : [r];
          const padded: (string | number | boolean)[] = [];
          for (let i = 0; i < maxCols; i++) {
            padded.push(normalizeCellValue(rowArr[i]));
          }
          return padded;
        });

        const anchorCell = extractTopLeftCell(startCell);
        const targetRange = sheet
          .getRange(anchorCell)
          .getResizedRange(normalizedMatrix.length - 1, maxCols - 1);

        targetRange.formulas = normalizedMatrix;
        targetRange.load("address");

        if (autoFit) {
          targetRange.format.autofitColumns();
          targetRange.format.autofitRows();
        }

        await context.sync();
        return {
          success: true,
          writtenAddress: targetRange.address,
          rowsWritten: normalizedMatrix.length,
          columnsWritten: maxCols,
        };
      });
    },
  },

  {
    label: "Aplicando formato a celdas en Excel",
    declaration: {
      name: "excel_format_range",
      description:
        "Aplica formato visual y numérico a un rango de celdas en Excel: colores de fondo y fuente, negritas, tamaño, formato de moneda/porcentaje/fecha, alineación y bordes.",
      parameters: {
        type: Type.OBJECT,
        properties: {
          address: {
            type: Type.STRING,
            description: "Rango a formatear, ej. 'A1:E1' o 'B2:D20'.",
          },
          sheetName: {
            type: Type.STRING,
            description: "Nombre opcional de la hoja.",
          },
          fillColor: {
            type: Type.STRING,
            description: "Color hexadecimal de fondo, ej. '#1F4E78' o '#E2EFDA'.",
          },
          fontColor: {
            type: Type.STRING,
            description: "Color hexadecimal del texto, ej. '#FFFFFF' o '#111827'.",
          },
          bold: {
            type: Type.BOOLEAN,
            description: "Texto en negrita.",
          },
          italic: {
            type: Type.BOOLEAN,
            description: "Texto en cursiva.",
          },
          fontSize: {
            type: Type.NUMBER,
            description: "Tamaño de fuente en puntos, ej. 11, 12, 14.",
          },
          numberFormat: {
            type: Type.STRING,
            description:
              "Formato numérico de Excel, ej. '$#,##0.00', '#,##0', '0.0%', 'yyyy-mm-dd'.",
          },
          horizontalAlignment: {
            type: Type.STRING,
            description: "Alineación horizontal: 'Left', 'Center' o 'Right'.",
          },
          borders: {
            type: Type.BOOLEAN,
            description: "Si es true, aplica bordes limpios a todas las celdas del rango.",
          },
          autoFit: {
            type: Type.BOOLEAN,
            description: "Ajusta ancho de columnas automáticamente.",
          },
        },
        required: ["address"],
      },
    },
    execute: async ({
      address,
      sheetName,
      fillColor,
      fontColor,
      bold,
      italic,
      fontSize,
      numberFormat,
      horizontalAlignment,
      borders,
      autoFit,
    }) => {
      return await Excel.run(async (context) => {
        const sheet = sheetName
          ? context.workbook.worksheets.getItem(sheetName)
          : context.workbook.worksheets.getActiveWorksheet();
        const range = sheet.getRange(address);
        range.load(["rowCount", "columnCount", "address"]);
        await context.sync();

        if (fillColor) range.format.fill.color = fillColor;
        if (fontColor) range.format.font.color = fontColor;
        if (typeof bold === "boolean") range.format.font.bold = bold;
        if (typeof italic === "boolean") range.format.font.italic = italic;
        if (typeof fontSize === "number") range.format.font.size = fontSize;

        if (numberFormat) {
          const fmtMatrix = Array.from({ length: range.rowCount }, () =>
            Array.from({ length: range.columnCount }, () => numberFormat)
          );
          range.numberFormat = fmtMatrix;
        }

        if (horizontalAlignment === "Left") {
          range.format.horizontalAlignment = Excel.HorizontalAlignment.left;
        } else if (horizontalAlignment === "Center") {
          range.format.horizontalAlignment = Excel.HorizontalAlignment.center;
        } else if (horizontalAlignment === "Right") {
          range.format.horizontalAlignment = Excel.HorizontalAlignment.right;
        }

        if (borders) {
          const edges: Excel.BorderIndex[] = [
            Excel.BorderIndex.edgeTop,
            Excel.BorderIndex.edgeBottom,
            Excel.BorderIndex.edgeLeft,
            Excel.BorderIndex.edgeRight,
            Excel.BorderIndex.insideHorizontal,
            Excel.BorderIndex.insideVertical,
          ];
          for (const edge of edges) {
            const border = range.format.borders.getItem(edge);
            border.style = Excel.BorderLineStyle.continuous;
            border.color = "#D1D5DB";
          }
        }

        if (autoFit !== false) {
          range.format.autofitColumns();
        }

        await context.sync();
        return { success: true, formattedRange: range.address };
      });
    },
  },

  {
    label: "Creando tabla estructurada en Excel",
    declaration: {
      name: "excel_create_table",
      description:
        "Convierte un rango de datos en una Tabla oficial de Excel con filtros y estilo profesional.",
      parameters: {
        type: Type.OBJECT,
        properties: {
          address: {
            type: Type.STRING,
            description: "Rango completo de la tabla incluyendo encabezados, ej. 'A1:E15'.",
          },
          hasHeaders: {
            type: Type.BOOLEAN,
            description: "Indica si la primera fila tiene encabezados (por defecto true).",
          },
          tableName: {
            type: Type.STRING,
            description: "Nombre opcional sin espacios para la tabla, ej. 'TablaVentas'.",
          },
          style: {
            type: Type.STRING,
            description:
              "Estilo de tabla de Excel, ej. 'TableStyleMedium2' (azul), 'TableStyleMedium7' (verde), 'TableStyleMedium3' (naranja).",
          },
          sheetName: {
            type: Type.STRING,
            description: "Hoja donde se creará la tabla.",
          },
        },
        required: ["address"],
      },
    },
    execute: async ({
      address,
      hasHeaders = true,
      tableName,
      style = "TableStyleMedium2",
      sheetName,
    }) => {
      return await Excel.run(async (context) => {
        const sheet = sheetName
          ? context.workbook.worksheets.getItem(sheetName)
          : context.workbook.worksheets.getActiveWorksheet();

        const table = sheet.tables.add(address, hasHeaders);
        if (tableName) {
          const safeName = String(tableName).replace(/[^a-zA-Z0-9_]/g, "_");
          if (/^[a-zA-Z_]/.test(safeName)) {
            table.name = safeName;
          }
        }
        table.style = style;
        table.getRange().format.autofitColumns();
        table.load("name");
        await context.sync();

        return { success: true, tableName: table.name, address };
      });
    },
  },

  {
    label: "Generando gráfico en Excel",
    declaration: {
      name: "excel_create_chart",
      description:
        "Crea un gráfico visual en Excel a partir de un rango de datos.",
      parameters: {
        type: Type.OBJECT,
        properties: {
          dataRange: {
            type: Type.STRING,
            description: "Rango con encabezados y datos numéricos para graficar, ej. 'A1:C10'.",
          },
          chartType: {
            type: Type.STRING,
            description:
              "Tipo de gráfico: 'ColumnClustered', 'BarClustered', 'Line', 'LineMarkers', 'Pie', 'Doughnut', 'Area' o 'XYScatter'.",
          },
          title: {
            type: Type.STRING,
            description: "Título del gráfico.",
          },
          topLeftCell: {
            type: Type.STRING,
            description: "Celda donde colocar la esquina superior izquierda del gráfico, ej. 'F2'.",
          },
          bottomRightCell: {
            type: Type.STRING,
            description: "Celda inferior derecha para definir el tamaño del gráfico, ej. 'M18'.",
          },
          sheetName: {
            type: Type.STRING,
            description: "Nombre opcional de la hoja.",
          },
        },
        required: ["dataRange", "chartType", "title"],
      },
    },
    execute: async ({
      dataRange,
      chartType,
      title,
      topLeftCell = "F2",
      bottomRightCell = "M18",
      sheetName,
    }) => {
      return await Excel.run(async (context) => {
        const sheet = sheetName
          ? context.workbook.worksheets.getItem(sheetName)
          : context.workbook.worksheets.getActiveWorksheet();

        const sourceRange = sheet.getRange(dataRange);
        const typeMap: Record<string, Excel.ChartType> = {
          ColumnClustered: Excel.ChartType.columnClustered,
          BarClustered: Excel.ChartType.barClustered,
          Line: Excel.ChartType.line,
          LineMarkers: Excel.ChartType.lineMarkers,
          Pie: Excel.ChartType.pie,
          Doughnut: Excel.ChartType.doughnut,
          Area: Excel.ChartType.area,
          XYScatter: Excel.ChartType.xyscatter,
        };

        const resolvedType = typeMap[chartType] || Excel.ChartType.columnClustered;
        const chart = sheet.charts.add(resolvedType, sourceRange, Excel.ChartSeriesBy.auto);
        chart.title.text = title;
        chart.title.visible = true;
        chart.setPosition(topLeftCell, bottomRightCell);
        chart.load("name");

        await context.sync();
        return { success: true, chartName: chart.name, title, chartType };
      });
    },
  },

  {
    label: "Gestionando hojas de cálculo",
    declaration: {
      name: "excel_manage_sheets",
      description:
        "Permite crear una hoja nueva, activar una hoja existente, renombrarla o limpiar un rango.",
      parameters: {
        type: Type.OBJECT,
        properties: {
          action: {
            type: Type.STRING,
            description: "Acción a ejecutar: 'create', 'activate', 'rename' o 'clearRange'.",
          },
          sheetName: {
            type: Type.STRING,
            description: "Nombre de la hoja objetivo o de la nueva hoja a crear.",
          },
          newName: {
            type: Type.STRING,
            description: "Nuevo nombre cuando action='rename'.",
          },
          rangeToClear: {
            type: Type.STRING,
            description: "Rango a limpiar cuando action='clearRange' (ej. 'A1:Z100').",
          },
        },
        required: ["action", "sheetName"],
      },
    },
    execute: async ({ action, sheetName, newName, rangeToClear }) => {
      return await Excel.run(async (context) => {
        if (action === "create") {
          const existing = context.workbook.worksheets.getItemOrNullObject(sheetName);
          await context.sync();
          let sheet: Excel.Worksheet;
          if (existing.isNullObject) {
            sheet = context.workbook.worksheets.add(sheetName);
          } else {
            sheet = existing;
          }
          sheet.activate();
          await context.sync();
          return { success: true, action: "create", activeSheet: sheetName };
        }

        const sheet = context.workbook.worksheets.getItem(sheetName);
        if (action === "activate") {
          sheet.activate();
        } else if (action === "rename" && newName) {
          sheet.name = newName;
        } else if (action === "clearRange" && rangeToClear) {
          sheet.getRange(rangeToClear).clear(Excel.ClearApplyTo.all);
        }
        await context.sync();
        return { success: true, action, sheetName: newName || sheetName };
      });
    },
  },
];
