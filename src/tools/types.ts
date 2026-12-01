import { FunctionDeclaration } from "@google/genai";

export type SupportedHost = "Excel" | "Word" | "PowerPoint" | "Unknown";

export interface AgentTool {
  declaration: FunctionDeclaration;
  label: string;
  execute: (args: Record<string, any>) => Promise<Record<string, any>>;
}
