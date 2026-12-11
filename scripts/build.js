import { readFile, readdir, mkdir, copyFile } from "node:fs/promises";
import { createHash } from "node:crypto";
import { fileURLToPath } from "node:url";
import { EXPORTER_VERSION, PRODUCT_NAME, USERSCRIPT_HEADER } from "../src/metadata.js";
import { CAPTURE_MATCHES, providerForId } from "../src/providers/registry.js";

const root = fileURLToPath(new URL("../", import.meta.url));
const pkg = JSON.parse(await readFile(root + "package.json", "utf8"));
const manifest = JSON.parse(await readFile(root + "extension/manifest.json", "utf8"));
if (pkg.version !== EXPORTER_VERSION || manifest.version !== EXPORTER_VERSION || manifest.name !== PRODUCT_NAME) {
  throw new Error("Package, runtime and extension identity/version disagree. Update all three before building.");
}
async function filesIn(directory) {
  const entries = await readdir(root + directory, {withFileTypes: true});
  const nested = await Promise.all(entries.map(entry => entry.isDirectory() ? filesIn(directory + "/" + entry.name) : [directory + "/" + entry.name]));
  return nested.flat().sort();
}
async function hashes(paths) {
  const entries = await Promise.all(paths.sort().map(async path => [path, createHash("sha256").update(await readFile(root + path)).digest("hex")]));
  return Object.fromEntries(entries);
}
const inputPaths = ["package.json", "bun.lock", "LICENSE", "THIRD-PARTY-NOTICES.txt", "scripts/build.js", "scripts/package-release.py",
  ...await filesIn("src"), ...await filesIn("extension"), ...await filesIn("licenses")];
const inputs = await hashes(inputPaths);
const license = await readFile(new URL("../LICENSE", import.meta.url), "utf8");
const notice = await readFile(new URL("../THIRD-PARTY-NOTICES.txt", import.meta.url), "utf8");
const mathLicense = await readFile(new URL("../licenses/KaTeX-LICENSE.txt", import.meta.url), "utf8");
const result = await Bun.build({
  entrypoints: [root + "src/main.js"],
  target: "browser",
  format: "iife",
  minify: false,
  sourcemap: "none",
  banner: USERSCRIPT_HEADER + "\n\n/*\n" + license + "\n" + notice + "\n" + mathLicense + "*/",
});
if (!result.success) throw new AggregateError(result.logs, "Userscript build failed.");
if (result.outputs.length !== 1) throw new Error("Expected one self-contained userscript.");
const output = await result.outputs[0].text();
await Bun.write(root + `ISC4-Chat-Exporter-${EXPORTER_VERSION}.user.js`, output);
await Bun.write(root + `ISC4-Chat-Exporter-${EXPORTER_VERSION}.txt`, output);
const extensionDir = root + "dist/isc4-extension/";
await mkdir(extensionDir, {recursive: true});
for (const entry of ["background", "workspace", "popup"]) {
  const bundle = await Bun.build({entrypoints: [root + `extension/${entry}.js`], target: "browser", format: "esm", sourcemap: "none", minify: false});
  if (!bundle.success) throw new AggregateError(bundle.logs, `Extension ${entry} build failed.`);
  if (bundle.outputs.length !== 1) throw new Error(`Expected one ${entry} bundle.`);
  await Bun.write(extensionDir + entry + ".js", await bundle.outputs[0].text());
}
const management = await Bun.build({entrypoints: [root + "src/main.js"], target: "browser", format: "iife", sourcemap: "none", minify: false});
if (!management.success) throw new AggregateError(management.logs, "M365 management build failed.");
await Bun.write(extensionDir + "m365-management.js", await management.outputs[0].text());
for (const file of ["workspace.html", "popup.html", "workspace.css"]) await copyFile(root + "extension/" + file, extensionDir + file);
manifest.host_permissions = CAPTURE_MATCHES;
const m365Matches = providerForId("m365").hosts.map(host => `https://${host}/*`);
manifest.content_scripts = [
  {matches: CAPTURE_MATCHES, js: ["observer.js"], run_at: "document_start", world: "MAIN"},
  {matches: m365Matches, js: ["m365-session.js"], run_at: "document_start", world: "MAIN", all_frames: true},
];
const observer = await Bun.build({entrypoints: [root + "src/providers/observer-entry.js"], target: "browser", format: "iife", sourcemap: "none", minify: false});
if (!observer.success) throw new AggregateError(observer.logs, "Passive observer build failed.");
await Bun.write(extensionDir + "observer.js", await observer.outputs[0].text());
const session = await Bun.build({entrypoints: [root + "src/browser-session-entry.js"], target: "browser", format: "iife", sourcemap: "none", minify: false});
if (!session.success) throw new AggregateError(session.logs, "M365 browser session capture build failed.");
if (session.outputs.length !== 1) throw new Error("Expected one M365 browser session capture bundle.");
await Bun.write(extensionDir + "m365-session.js", await session.outputs[0].text());
await Bun.write(extensionDir + "manifest.json", JSON.stringify(manifest, null, 2) + "\n");
for (const file of ["LICENSE", "THIRD-PARTY-NOTICES.txt"]) await copyFile(root + file, extensionDir + file);
await mkdir(extensionDir + "licenses", {recursive: true});
await copyFile(root + "licenses/KaTeX-LICENSE.txt", extensionDir + "licenses/KaTeX-LICENSE.txt");
const outputPaths = ["background.js", "workspace.js", "popup.js", "m365-management.js", "m365-session.js", "observer.js", "manifest.json",
  "workspace.html", "popup.html", "workspace.css", "LICENSE", "THIRD-PARTY-NOTICES.txt", "licenses/KaTeX-LICENSE.txt"]
  .map(path => "dist/isc4-extension/" + path).sort();
const actualPaths = (await filesIn("dist/isc4-extension")).filter(path => path !== "dist/isc4-extension/build-info.json");
if (JSON.stringify(actualPaths) !== JSON.stringify(outputPaths)) throw new Error("Unexpected extension output files. Build in a clean output directory before packaging.");
const outputs = await hashes([`ISC4-Chat-Exporter-${EXPORTER_VERSION}.user.js`, `ISC4-Chat-Exporter-${EXPORTER_VERSION}.txt`, ...outputPaths]);
if (JSON.stringify(await hashes(inputPaths)) !== JSON.stringify(inputs)) throw new Error("Source changed during build. Build again before packaging.");
await Bun.write(extensionDir + "build-info.json", JSON.stringify({schemaVersion: 1, version: EXPORTER_VERSION, inputs, outputs}, null, 2) + "\n");
console.log(`Built ${EXPORTER_VERSION}: ${Buffer.byteLength(output)} bytes, one browser bundle.`);
console.log("Built ISC4 MV3 extension: dist/isc4-extension");
