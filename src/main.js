import { CopilotCore } from "./copilot-core.js";
import { installExportUI } from "./export-ui.js";

const core = CopilotCore.create(window);
core.installHooks();
installExportUI(core);
