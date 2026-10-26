import { readFile } from "node:fs/promises";
import { fileURLToPath } from "node:url";
import { EXPORTER_VERSION, USERSCRIPT_HEADER } from "../src/metadata.js";

const root = fileURLToPath(new URL("../", import.meta.url));
const license = await readFile(new URL("../LICENSE", import.meta.url), "utf8");
const notice = await readFile(new URL("../THIRD-PARTY-NOTICES.txt", import.meta.url), "utf8");
const result = await Bun.build({
  entrypoints: [root + "src/main.js"],
  target: "browser",
  format: "iife",
  minify: false,
  sourcemap: "none",
  banner: USERSCRIPT_HEADER + "\n\n/*\n" + license + "\n" + notice + "*/",
});
if (!result.success) throw new AggregateError(result.logs, "Userscript build failed.");
if (result.outputs.length !== 1) throw new Error("Expected one self-contained userscript.");
const output = await result.outputs[0].text();
await Bun.write(root + `M365-Copilot-Exporter-${EXPORTER_VERSION}.user.js`, output);
await Bun.write(root + `Copilot-${EXPORTER_VERSION}.txt`, output);
console.log(`Built ${EXPORTER_VERSION}: ${Buffer.byteLength(output)} bytes, one browser bundle.`);
