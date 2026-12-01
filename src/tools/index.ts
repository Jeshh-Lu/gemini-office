import { excelTools } from "./excelTools";
import { wordTools } from "./wordTools";
import { pptTools } from "./pptTools";
import { AgentTool, SupportedHost } from "./types";

export function detectOfficeHost(): SupportedHost {
  try {
    if (typeof Office !== "undefined" && Office.context && Office.context.host) {
      switch (Office.context.host) {
        case Office.HostType.Excel:
          return "Excel";
        case Office.HostType.Word:
          return "Word";
        case Office.HostType.PowerPoint:
          return "PowerPoint";
      }
    }
  } catch {
    // Running outside Office preview
  }
  return "Unknown";
}

export function getToolsForHost(host: SupportedHost): AgentTool[] {
  switch (host) {
    case "Excel":
      return excelTools;
    case "Word":
      return wordTools;
    case "PowerPoint":
      return pptTools;
    default:
      return [];
  }
}
