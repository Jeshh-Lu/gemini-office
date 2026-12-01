import DOMPurify from "dompurify";
import { marked } from "marked";
import {
  DEFAULT_MODELS,
  fetchAvailableGeminiModels,
  GeminiModelOption,
  GeminiOfficeAgent,
  ToolExecutionEvent,
} from "./agent/geminiAgent";
import { detectOfficeHost } from "./tools";
import { SupportedHost } from "./tools/types";

const STORAGE_KEY_API = "gemini_office_api_key";
const STORAGE_KEY_MODEL = "gemini_office_model";

interface QuickAction {
  label: string;
  prompt: string;
}

const QUICK_ACTIONS_BY_HOST: Record<SupportedHost, QuickAction[]> = {
  Excel: [
    {
      label: "📊 Analizar los datos de esta hoja",
      prompt:
        "Inspecciona los datos de la hoja activa y dame un análisis ejecutivo con los hallazgos, métricas principales y anomalías.",
    },
    {
      label: "🧮 Crear plantilla financiera con fórmulas y gráfico",
      prompt:
        "Crea en la hoja actual una tabla financiera de ingresos y costos mensuales (Enero a Junio), agrega fórmulas automáticas de Utilidad y Margen %, aplica formato ejecutivo de moneda/porcentaje y genera un gráfico comparativo.",
    },
    {
      label: "✨ Dar formato profesional a mis datos",
      prompt:
        "Revisa el rango usado de mi hoja activa, conviértelo en una tabla bien formateada, ajusta anchos de columna y aplica formatos numéricos claros.",
    },
  ],
  Word: [
    {
      label: "✍️ Mejorar la redacción del texto seleccionado",
      prompt:
        "Lee el texto que tengo seleccionado en Word y reescríbelo con un estilo ejecutivo, claro y sin errores ortográficos reemplazando la selección.",
    },
    {
      label: "📄 Redactar propuesta o informe estructurado",
      prompt:
        "Inserta en este documento una propuesta ejecutiva de proyecto bien estructurada con títulos, objetivos, alcance en viñetas y una tabla de cronograma.",
    },
    {
      label: "🔎 Resumir todo el documento actual",
      prompt:
        "Lee todo el contenido del documento de Word y dame un resumen ejecutivo con los puntos clave y conclusiones.",
    },
  ],
  PowerPoint: [
    {
      label: "🎨 Generar presentación ejecutiva (5 diapositivas)",
      prompt:
        "Crea una presentación moderna de 5 diapositivas sobre Plan Estratégico de Innovación con IA: incluye portada oscura, diapositiva de KPIs clave, comparativa en dos columnas, hoja de ruta en viñetas y cierre.",
    },
    {
      label: "📈 Agregar diapositiva de métricas / KPIs",
      prompt:
        "Crea una nueva diapositiva con diseño 'kpi_cards' mostrando 3 indicadores clave de negocio impactantes.",
    },
    {
      label: "📋 Analizar y resumir esta presentación",
      prompt:
        "Inspecciona todas las diapositivas de la presentación abierta y hazme un resumen ejecutivo de su narrativa.",
    },
  ],
  Unknown: [
    {
      label: "👋 ¿Qué puedes hacer en Excel, Word y PowerPoint?",
      prompt:
        "Explícame brevemente todas las herramientas que tienes para editar archivos de Excel, Word y PowerPoint.",
    },
  ],
};

let currentHost: SupportedHost = "Unknown";
let agent = new GeminiOfficeAgent("Unknown");
let activeAbortController: AbortController | null = null;

// DOM Elements
const appShell = document.getElementById("app") as HTMLDivElement;
const hostBadge = document.getElementById("host-badge") as HTMLSpanElement;
const settingsPanel = document.getElementById("settings-panel") as HTMLElement;
const settingsToggleBtn = document.getElementById("settings-toggle-btn") as HTMLButtonElement;
const clearChatBtn = document.getElementById("clear-chat-btn") as HTMLButtonElement;
const apiKeyInput = document.getElementById("api-key-input") as HTMLInputElement;
const toggleKeyVisibilityBtn = document.getElementById("toggle-key-visibility") as HTMLButtonElement;
const modelSelect = document.getElementById("model-select") as HTMLSelectElement;
const refreshModelsBtn = document.getElementById("refresh-models-btn") as HTMLButtonElement;
const saveSettingsBtn = document.getElementById("save-settings-btn") as HTMLButtonElement;
const settingsStatus = document.getElementById("settings-status") as HTMLSpanElement;

const chatContainer = document.getElementById("chat-container") as HTMLElement;
const welcomeCard = document.getElementById("welcome-card") as HTMLDivElement;
const welcomeTitle = document.getElementById("welcome-title") as HTMLHeadingElement;
const quickActionsContainer = document.getElementById("quick-actions") as HTMLDivElement;
const messagesList = document.getElementById("messages-list") as HTMLDivElement;

const promptInput = document.getElementById("prompt-input") as HTMLTextAreaElement;
const activeModelPill = document.getElementById("active-model-pill") as HTMLSpanElement;
const sendBtn = document.getElementById("send-btn") as HTMLButtonElement;
const stopBtn = document.getElementById("stop-btn") as HTMLButtonElement;

function renderMarkdown(md: string): string {
  const rawHtml = marked.parse(md, { async: false }) as string;
  return DOMPurify.sanitize(rawHtml);
}

function populateModelsDropdown(models: GeminiModelOption[], selectedId?: string) {
  modelSelect.innerHTML = "";
  const target = selectedId || localStorage.getItem(STORAGE_KEY_MODEL) || DEFAULT_MODELS[0].id;

  let found = false;
  for (const m of models) {
    const opt = document.createElement("option");
    opt.value = m.id;
    opt.textContent = m.displayName;
    if (m.id === target) {
      opt.selected = true;
      found = true;
    }
    modelSelect.appendChild(opt);
  }

  if (!found && models.length > 0) {
    modelSelect.value = models[0].id;
  }

  activeModelPill.textContent = modelSelect.value;
}

function configureHostUI(host: SupportedHost) {
  currentHost = host;
  agent.setHost(host);
  appShell.dataset.host = host;

  const hostNames: Record<SupportedHost, string> = {
    Excel: "Excel",
    Word: "Word",
    PowerPoint: "PowerPoint",
    Unknown: "Vista Web",
  };
  hostBadge.textContent = hostNames[host];

  welcomeTitle.textContent =
    host === "Unknown"
      ? "Hola, soy Gemini para Office 365"
      : `Hola, soy Gemini en ${hostNames[host]}`;

  quickActionsContainer.innerHTML = "";
  for (const action of QUICK_ACTIONS_BY_HOST[host]) {
    const btn = document.createElement("button");
    btn.type = "button";
    btn.className = "quick-chip";
    btn.textContent = action.label;
    btn.addEventListener("click", () => {
      promptInput.value = action.prompt;
      void handleSend();
    });
    quickActionsContainer.appendChild(btn);
  }
}

function scrollToBottom() {
  chatContainer.scrollTop = chatContainer.scrollHeight;
}

function appendUserMessage(text: string) {
  welcomeCard.classList.add("hidden");
  const wrapper = document.createElement("div");
  wrapper.className = "msg user";

  const bubble = document.createElement("div");
  bubble.className = "msg-bubble";
  bubble.textContent = text;

  wrapper.appendChild(bubble);
  messagesList.appendChild(wrapper);
  scrollToBottom();
}

function createAssistantTurnCard() {
  const wrapper = document.createElement("div");
  wrapper.className = "msg assistant";

  const bubble = document.createElement("div");
  bubble.className = "msg-bubble";

  const traces = document.createElement("div");
  traces.className = "tool-traces";

  const content = document.createElement("div");
  content.className = "msg-content";
  content.innerHTML = `<span class="thinking-dots">Gemini está pensando...</span>`;

  bubble.appendChild(traces);
  bubble.appendChild(content);
  wrapper.appendChild(bubble);
  messagesList.appendChild(wrapper);
  scrollToBottom();

  const pillElements = new Map<string, HTMLDivElement>();

  return {
    updateTool(event: ToolExecutionEvent) {
      let pill = pillElements.get(event.id);
      if (!pill) {
        pill = document.createElement("div");
        pillElements.set(event.id, pill);
        traces.appendChild(pill);
      }

      pill.className = `tool-pill ${event.status}`;
      if (event.status === "running") {
        pill.innerHTML = `<span class="spinner"></span><span>${event.label}...</span>`;
      } else if (event.status === "done") {
        pill.innerHTML = `<span>✓</span><span>${event.label}</span>`;
      } else {
        pill.innerHTML = `<span>⚠</span><span>${event.label}${event.summary ? `: ${event.summary}` : ""}</span>`;
      }
      scrollToBottom();
    },
    setFinalMarkdown(markdown: string) {
      content.innerHTML = renderMarkdown(markdown);
      scrollToBottom();
    },
    setError(message: string) {
      content.innerHTML = `<p style="color:#b91c1c;font-weight:600;">⚠ ${DOMPurify.sanitize(message)}</p>`;
      scrollToBottom();
    },
  };
}

function setBusyState(busy: boolean) {
  sendBtn.disabled = busy;
  promptInput.disabled = busy;
  if (busy) {
    stopBtn.classList.remove("hidden");
  } else {
    stopBtn.classList.add("hidden");
    promptInput.focus();
  }
}

async function handleSend() {
  const text = promptInput.value.trim();
  if (!text || activeAbortController) return;

  const savedKey = (localStorage.getItem(STORAGE_KEY_API) || apiKeyInput.value).trim();
  if (!savedKey) {
    settingsPanel.classList.remove("hidden");
    settingsStatus.textContent = "Ingresa tu API Key de Google AI Studio primero.";
    settingsStatus.className = "settings-status err";
    apiKeyInput.focus();
    return;
  }

  const chosenModel = modelSelect.value || DEFAULT_MODELS[0].id;
  promptInput.value = "";
  promptInput.style.height = "auto";

  appendUserMessage(text);
  const assistantCard = createAssistantTurnCard();

  activeAbortController = new AbortController();
  setBusyState(true);

  try {
    const reply = await agent.sendMessage({
      apiKey: savedKey,
      model: chosenModel,
      userMessage: text,
      onToolEvent: (ev) => assistantCard.updateTool(ev),
      abortSignal: activeAbortController.signal,
    });
    assistantCard.setFinalMarkdown(reply);
  } catch (err: any) {
    assistantCard.setError(err?.message || String(err));
  } finally {
    activeAbortController = null;
    setBusyState(false);
  }
}

async function refreshAndSaveSettings(showSuccessNotice = true) {
  const key = apiKeyInput.value.trim();
  if (!key) {
    settingsStatus.textContent = "Pega una API Key válida.";
    settingsStatus.className = "settings-status err";
    return;
  }

  localStorage.setItem(STORAGE_KEY_API, key);
  settingsStatus.textContent = "Verificando con Google AI...";
  settingsStatus.className = "settings-status";

  try {
    const models = await fetchAvailableGeminiModels(key);
    const preferred = modelSelect.value || localStorage.getItem(STORAGE_KEY_MODEL) || undefined;
    populateModelsDropdown(models, preferred);
    localStorage.setItem(STORAGE_KEY_MODEL, modelSelect.value);
    activeModelPill.textContent = modelSelect.value;

    if (showSuccessNotice) {
      settingsStatus.textContent = `✓ Conectado (${models.length} modelos disponibles)`;
      settingsStatus.className = "settings-status ok";
      setTimeout(() => {
        settingsPanel.classList.add("hidden");
      }, 900);
    }
  } catch (err: any) {
    settingsStatus.textContent = err?.message || "Error al validar API Key.";
    settingsStatus.className = "settings-status err";
  }
}

// Event Listeners
settingsToggleBtn.addEventListener("click", () => {
  settingsPanel.classList.toggle("hidden");
});

toggleKeyVisibilityBtn.addEventListener("click", () => {
  apiKeyInput.type = apiKeyInput.type === "password" ? "text" : "password";
});

refreshModelsBtn.addEventListener("click", () => {
  void refreshAndSaveSettings(false);
});

saveSettingsBtn.addEventListener("click", () => {
  void refreshAndSaveSettings(true);
});

modelSelect.addEventListener("change", () => {
  localStorage.setItem(STORAGE_KEY_MODEL, modelSelect.value);
  activeModelPill.textContent = modelSelect.value;
});

clearChatBtn.addEventListener("click", () => {
  agent.clearHistory();
  messagesList.innerHTML = "";
  welcomeCard.classList.remove("hidden");
});

stopBtn.addEventListener("click", () => {
  activeAbortController?.abort();
});

sendBtn.addEventListener("click", () => {
  void handleSend();
});

promptInput.addEventListener("keydown", (e) => {
  if (e.key === "Enter" && !e.shiftKey) {
    e.preventDefault();
    void handleSend();
  }
});

promptInput.addEventListener("input", () => {
  promptInput.style.height = "auto";
  promptInput.style.height = `${Math.min(promptInput.scrollHeight, 120)}px`;
});

// Initialize settings & Office runtime
function initApp() {
  const existingKey = localStorage.getItem(STORAGE_KEY_API) || "";
  const existingModel = localStorage.getItem(STORAGE_KEY_MODEL) || DEFAULT_MODELS[0].id;
  apiKeyInput.value = existingKey;
  populateModelsDropdown(DEFAULT_MODELS, existingModel);

  if (!existingKey) {
    settingsPanel.classList.remove("hidden");
  } else {
    // Refresh models quietly in the background
    fetchAvailableGeminiModels(existingKey)
      .then((models) => populateModelsDropdown(models, existingModel))
      .catch(() => {});
  }

  if (typeof Office !== "undefined" && Office.onReady) {
    Office.onReady(() => {
      const detected = detectOfficeHost();
      configureHostUI(detected);
    });
  } else {
    configureHostUI("Unknown");
  }
}

initApp();
