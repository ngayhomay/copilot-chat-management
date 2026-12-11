import { CopilotCore } from "./copilot-core.js";
import { installExportUI } from "./export-ui.js";
import { installBrowserSessionCapture } from "./browser-session.js";

installBrowserSessionCapture(window);

const existing = document.getElementById("m365ce-backup-root");
if (existing) existing.shadowRoot?.getElementById("open-exporter")?.click();
else {
  const core = CopilotCore.create(window);
  core.installHooks();
  installExportUI(core);
}
