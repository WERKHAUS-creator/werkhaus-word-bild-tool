import assert from "node:assert/strict";
import { readFile, stat, writeFile } from "node:fs/promises";
import path from "node:path";
import ts from "typescript";

const dir = process.argv[2];
if (!dir) throw new Error("Aufruf: node scripts/test-real-project.mjs <Testordner>");
const original = JSON.parse(await readFile(path.join(dir, "werkhaus_bilddokumentation3.json"), "utf8"));
const source = await readFile(new URL("../src/taskpane/projectFile.ts", import.meta.url), "utf8");
const js = ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.ES2022, target: ts.ScriptTarget.ES2022 } }).outputText;
const { parseBilddatenProjectFile, mergeFolderImagesWithProject, exportProjectJson } = await import(`data:text/javascript;base64,${Buffer.from(js).toString("base64")}`);
const parsed = parseBilddatenProjectFile(JSON.stringify(original));
assert.ok(parsed);
const items = await Promise.all(original.images.map(async (image) => ({
  id: image.path, name: path.basename(image.path), key: image.path, relativePath: image.path,
  fullPath: path.join(dir, image.path), size: (await stat(path.join(dir, image.path))).size,
  lastModified: 0, selected: true, visible: true, caption: "", includeCaptionInWord: true,
})));
const merged = mergeFolderImagesWithProject(items, parsed.projectFile);
assert.equal(merged.matchResult.matches.length, original.images.length);
assert.equal(merged.matchResult.unmatchedProjectImages.length, 0);
const output = exportProjectJson(merged.projectFile);
const savePath = path.join(dir, `test-rueckspeicherung-${Date.now()}.json`);
await writeFile(savePath, output, { flag: "wx" });
const saved = JSON.parse(await readFile(savePath, "utf8"));
assert.ok(parseBilddatenProjectFile(JSON.stringify(saved)));
for (const [key, value] of Object.entries(original)) {
  if (key !== "images") assert.deepEqual(saved[key], value, `Projektfeld ${key}`);
}
assert.equal(saved.images.length, original.images.length);
for (const [index, image] of original.images.entries()) {
  for (const [key, value] of Object.entries(image)) assert.deepEqual(saved.images[index][key], value, `Bild ${index + 1}, Feld ${key}`);
}
console.log(`${original.images.length} Bilddateien vorhanden, zugeordnet und alle vorhandenen JSON-Felder in Testdatei erhalten: ${savePath}`);
