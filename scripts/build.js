import { readFile, readdir, mkdir, copyFile, unlink, lstat } from "node:fs/promises";
import { createHash } from "node:crypto";
import { fileURLToPath } from "node:url";
import { EXPORTER_VERSION, PRODUCT_NAME } from "../src/metadata.js";
import { CAPTURE_MATCHES } from "../src/providers/registry.js";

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
const extensionDir = root + "dist/isc4-extension/";
await mkdir(extensionDir, {recursive: true});
// Retire only known generated bundles from a previous unpacked build.
// Never overwrite user edits or follow links while cleaning up older versions.
const previous = await readFile(extensionDir + "build-info.json", "utf8").then(JSON.parse, error => {
  if (error.code !== "ENOENT") throw error;
  return {};
});
for (const filename of ["observer.js", "m365-session.js", "m365-management.js"]) {
  const path = "dist/isc4-extension/" + filename;
  const stat = await lstat(root + path).catch(error => {
    if (error.code !== "ENOENT") throw error;
  });
  if (!stat) continue;
  if (!stat.isFile() || previous.outputs?.[path] !== (await hashes([path]))[path]) {
    throw new Error("Unexpected file in the extension output. Preserve your changes before rebuilding: " + path);
  }
  await unlink(root + path);
}
const entries = ["background", "workspace", "popup"];
for (const entry of entries) {
  const bundle = await Bun.build({entrypoints: [root + `extension/${entry}.js`], target: "browser", format: "esm", sourcemap: "none", minify: false});
  if (!bundle.success) throw new AggregateError(bundle.logs, `Extension ${entry} build failed.`);
  if (bundle.outputs.length !== 1) throw new Error(`Expected one ${entry} bundle.`);
  await Bun.write(extensionDir + entry + ".js", await bundle.outputs[0].text());
}
const stylesAndPages = ["workspace.html", "popup.html", "workspace.css", "popup.css", "m365-ui.css"];
for (const file of stylesAndPages) await copyFile(root + "extension/" + file, extensionDir + file);
manifest.host_permissions = [...manifest.host_permissions, ...CAPTURE_MATCHES];
await Bun.write(extensionDir + "manifest.json", JSON.stringify(manifest, null, 2) + "\n");
for (const file of ["LICENSE", "THIRD-PARTY-NOTICES.txt"]) await copyFile(root + file, extensionDir + file);
await mkdir(extensionDir + "licenses", {recursive: true});
await copyFile(root + "licenses/KaTeX-LICENSE.txt", extensionDir + "licenses/KaTeX-LICENSE.txt");
const outputPaths = [...entries.map(entry => entry + ".js"), ...stylesAndPages, "manifest.json",
  "LICENSE", "THIRD-PARTY-NOTICES.txt", "licenses/KaTeX-LICENSE.txt"]
  .map(path => "dist/isc4-extension/" + path).sort();
const actualPaths = (await filesIn("dist/isc4-extension")).filter(path => path !== "dist/isc4-extension/build-info.json");
if (JSON.stringify(actualPaths) !== JSON.stringify(outputPaths)) throw new Error("Unexpected extension output files. Build in a clean output directory before packaging.");
const outputs = await hashes(outputPaths);
if (JSON.stringify(await hashes(inputPaths)) !== JSON.stringify(inputs)) throw new Error("Source changed during build. Build again before packaging.");
await Bun.write(extensionDir + "build-info.json", JSON.stringify({schemaVersion: 1, version: EXPORTER_VERSION, inputs, outputs}, null, 2) + "\n");
console.log("Built ISC4 MV3 extension " + EXPORTER_VERSION + " in dist/isc4-extension");
