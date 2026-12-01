import { GoogleGenAI, Interactions } from "@google/genai";
import { getToolsForHost } from "../tools";
import { AgentTool, SupportedHost } from "../tools/types";

export interface ToolExecutionEvent {
  id: string;
  toolName: string;
  label: string;
  status: "running" | "done" | "error";
  summary?: string;
}

export interface GeminiModelOption {
  id: string;
  displayName: string;
}

export const DEFAULT_MODELS: GeminiModelOption[] = [
  { id: "gemini-4-hydrogen", displayName: "Gemini 4 Hydrogen (Rápido y Agéntico - Recomendado)" },
  { id: "gemini-4-argon", displayName: "Gemini 4 Argon (Razonamiento ágil)" },
  { id: "gemini-4-neon", displayName: "Gemini 4 Neon (Inteligencia avanzada)" },
  { id: "gemini-4-carbon", displayName: "Gemini 4 Carbon (Razonamiento profundo)" },
  { id: "gemini-3.5-flash-lite", displayName: "Gemini 3.5 Flash-Lite (Ultra ligero)" },
];

function normalizeSchemaToJsonSchema(schema: any): any {
  if (!schema || typeof schema !== "object") return schema;
  if (Array.isArray(schema)) return schema.map(normalizeSchemaToJsonSchema);

  const out: Record<string, any> = {};
  for (const [k, v] of Object.entries(schema)) {
    if (k === "type" && typeof v === "string") {
      out[k] = v.toLowerCase();
    } else if (k === "properties" && v && typeof v === "object") {
      const props: Record<string, any> = {};
      for (const [pk, pv] of Object.entries(v)) {
        props[pk] = normalizeSchemaToJsonSchema(pv);
      }
      out[k] = props;
    } else {
      out[k] = normalizeSchemaToJsonSchema(v);
    }
  }
  return out;
}

export async function fetchAvailableGeminiModels(apiKey: string): Promise<GeminiModelOption[]> {
  const cleanKey = apiKey.trim();
  if (!cleanKey) return DEFAULT_MODELS;

  const res = await fetch(
    `https://generativelanguage.googleapis.com/v1beta/models?key=${encodeURIComponent(cleanKey)}`
  );
  if (!res.ok) {
    const errBody = await res.text();
    throw new Error(`No se pudo verificar la API Key (${res.status}): ${errBody}`);
  }

  const data = await res.json();
  const models: GeminiModelOption[] = [];

  for (const m of data.models || []) {
    const methods: string[] = m.supportedGenerationMethods || [];
    const rawName: string = String(m.name || "").replace(/^models\//, "");
    const isDeprecated =
      rawName.startsWith("gemini-2.5") ||
      rawName.startsWith("gemini-2.0") ||
      rawName.startsWith("gemini-1.5") ||
      rawName.startsWith("gemini-1.0");

    if (
      !isDeprecated &&
      methods.includes("generateContent") &&
      rawName.startsWith("gemini") &&
      !rawName.includes("tts") &&
      !rawName.includes("image") &&
      !rawName.includes("embedding") &&
      !rawName.includes("transcribe") &&
      !rawName.includes("decision") &&
      !rawName.includes("aqa")
    ) {
      models.push({
        id: rawName,
        displayName: m.displayName ? `${m.displayName} (${rawName})` : rawName,
      });
    }
  }

  const score = (id: string) => {
    if (id === "gemini-4-hydrogen") return 500;
    if (id.startsWith("gemini-4")) return 400;
    if (id.startsWith("gemini-3")) return 300;
    return 100;
  };
  models.sort((a, b) => score(b.id) - score(a.id) || a.id.localeCompare(b.id));

  return models.length > 0 ? models : DEFAULT_MODELS;
}

function buildSystemInstruction(host: SupportedHost): string {
  return `Eres Gemini, un agente de inteligencia artificial experto creado por Google e integrado directamente como complemento nativo dentro de Microsoft Office 365 (aplicación actual: ${host}).

Reglas clave de comportamiento:
1. Responde siempre en español claro, conciso y profesional (salvo que el usuario te hable en otro idioma).
2. Eres un AGENTE ACTIVO con herramientas reales conectadas al documento abierto:
   - Antes de editar o analizar contenido existente, inspecciona primero el contexto actual del archivo con la herramienta de lectura correspondiente si aún no conoces su estructura.
   - Cuando el usuario te pida crear, calcular, redactar, dar formato, graficar o diseñar diapositivas, EJECUTA directamente las herramientas necesarias paso a paso hasta dejar un resultado impecable y profesional.
3. Cuida los detalles visuales:
   - En Excel: escribe fórmulas estándar en inglés (ej. =SUM, =AVERAGE, =IF, =XLOOKUP; Excel las traduce solo al español del usuario), aplica formato de encabezados con buen contraste, formatos de moneda/porcentaje donde corresponda, convierte listas grandes en Tablas o agrega gráficos cuando aporte valor.
   - En Word: estructura documentos con HTML limpio (<h1>, <h2>, <p>, <ul>, <strong>) o tablas estilizadas para que luzcan como documentos ejecutivos reales.
   - En PowerPoint: diseña diapositivas variadas combinando portadas ('title_cover'), métricas ('kpi_cards'), comparativas ('two_columns') y puntos clave ('title_and_bullets') con textos breves e impactantes, sin saturar las diapositivas.
4. Si estás fuera de Office (modo vista previa en navegador: Unknown), indícale amablemente al usuario que puede probar el chat contigo y que las herramientas de edición se activan automáticamente al abrir el panel dentro de Excel, Word o PowerPoint.`;
}

export class GeminiOfficeAgent {
  private lastInteractionId: string | null = null;
  private host: SupportedHost;
  private tools: AgentTool[];

  constructor(host: SupportedHost) {
    this.host = host;
    this.tools = getToolsForHost(host);
  }

  public setHost(host: SupportedHost) {
    if (this.host !== host) {
      this.host = host;
      this.tools = getToolsForHost(host);
    }
  }

  public clearHistory() {
    this.lastInteractionId = null;
  }

  public async sendMessage(params: {
    apiKey: string;
    model: string;
    userMessage: string;
    onToolEvent?: (event: ToolExecutionEvent) => void;
    abortSignal?: AbortSignal;
  }): Promise<string> {
    const { apiKey, model, userMessage, onToolEvent, abortSignal } = params;

    if (!apiKey.trim()) {
      throw new Error(
        "Falta tu API Key de Gemini. Haz clic en el botón de Configuración (⚙️) arriba a la derecha para ingresarla."
      );
    }

    const ai = new GoogleGenAI({ apiKey: apiKey.trim() });

    const toolMap = new Map<string, AgentTool>();
    for (const t of this.tools) {
      if (t.declaration.name) {
        toolMap.set(t.declaration.name, t);
      }
    }

    const interactionTools =
      this.tools.length > 0
        ? this.tools.map((t) => ({
            type: "function" as const,
            name: t.declaration.name!,
            description: t.declaration.description || "",
            parameters: normalizeSchemaToJsonSchema(
              t.declaration.parameters || { type: "object", properties: {} }
            ),
          }))
        : undefined;

    const systemInstruction = buildSystemInstruction(this.host);
    const maxRounds = 12;

    let interaction = await ai.interactions.create({
      model,
      input: userMessage,
      system_instruction: systemInstruction,
      previous_interaction_id: this.lastInteractionId || undefined,
      tools: interactionTools,
    });

    for (let round = 0; round < maxRounds; round++) {
      if (abortSignal?.aborted) {
        throw new Error("Operación cancelada por el usuario.");
      }

      const steps = interaction.steps || [];
      const functionCalls = steps.filter(
        (step): step is Extract<Interactions.Step, { type: "function_call" }> =>
          step.type === "function_call"
      );

      if (functionCalls.length === 0) {
        this.lastInteractionId = interaction.id || this.lastInteractionId;
        return interaction.output_text || "Listo, cambios aplicados.";
      }

      const functionResults: Interactions.FunctionResultStep[] = [];

      for (let i = 0; i < functionCalls.length; i++) {
        if (abortSignal?.aborted) {
          throw new Error("Operación cancelada por el usuario.");
        }

        const call = functionCalls[i];
        const fnName = call.name || "unknown_tool";
        const callId = call.id || `${round}-${i}`;
        const toolDef = toolMap.get(fnName);
        const eventId = `${Date.now()}-${round}-${i}`;
        const label = toolDef?.label || `Ejecutando ${fnName}`;

        onToolEvent?.({
          id: eventId,
          toolName: fnName,
          label,
          status: "running",
        });

        let resultPayload: Record<string, any>;
        let isError = false;

        if (!toolDef) {
          isError = true;
          resultPayload = { error: `Herramienta desconocida: ${fnName}` };
          onToolEvent?.({
            id: eventId,
            toolName: fnName,
            label,
            status: "error",
            summary: resultPayload.error,
          });
        } else {
          try {
            const args = (call.arguments as Record<string, any>) || {};
            resultPayload = await toolDef.execute(args);
            isError = Boolean(resultPayload.error);
            onToolEvent?.({
              id: eventId,
              toolName: fnName,
              label,
              status: isError ? "error" : "done",
              summary: isError ? String(resultPayload.error) : undefined,
            });
          } catch (err: any) {
            isError = true;
            const errMsg = err?.message || String(err);
            resultPayload = { error: errMsg };
            onToolEvent?.({
              id: eventId,
              toolName: fnName,
              label,
              status: "error",
              summary: errMsg,
            });
          }
        }

        functionResults.push({
          type: "function_result",
          call_id: callId,
          name: fnName,
          is_error: isError,
          result: JSON.stringify(resultPayload),
        });
      }

      interaction = await ai.interactions.create({
        model,
        previous_interaction_id: interaction.id,
        system_instruction: systemInstruction,
        tools: interactionTools,
        input: functionResults,
      });
    }

    this.lastInteractionId = interaction.id || this.lastInteractionId;
    return (
      interaction.output_text ||
      "Se alcanzó el límite de pasos automáticos en este turno. Dime si deseas que continúe."
    );
  }
}
