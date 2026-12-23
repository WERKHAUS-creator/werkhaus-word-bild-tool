import assert from "node:assert/strict";
import { readFile } from "node:fs/promises";
import test from "node:test";

const projectSourceUrl = new URL("../src/taskpane/projectFile.ts", import.meta.url);
const taskpaneSourceUrl = new URL("../src/taskpane/taskpane.ts", import.meta.url);

async function loadProjectFileModule() {
  try {
    const ts = await import("typescript");
    const source = await readFile(projectSourceUrl, "utf8");
    const result = ts.transpileModule(source, {
      compilerOptions: {
        module: ts.ModuleKind.ES2022,
        target: ts.ScriptTarget.ES2022,
      },
      reportDiagnostics: true,
    });
    const errors = (result.diagnostics || []).filter(
      (diagnostic) => diagnostic.category === ts.DiagnosticCategory.Error
    );
    assert.equal(errors.length, 0, "projectFile.ts should transpile without TypeScript errors");
    const encoded = Buffer.from(result.outputText, "utf8").toString("base64");
    return import(`data:text/javascript;base64,${encoded}`);
  } catch (error) {
    // Node versions with built-in TypeScript stripping can run the source directly.
    if (Number(process.versions.node.split(".")[0]) >= 22) {
      return import(projectSourceUrl);
    }
    throw error;
  }
}

const {
  PROJECT_SCHEMA,
  PROJECT_FILE_NAME,
  chooseProjectFileName,
  isSharedProjectText,
  projectFileSnapshotMatches,
  buildBilddatenProjectFile,
  exportProjectJson,
  matchProjectImagesToItems,
  mergeFolderImagesWithProject,
  parseBilddatenProjectFile,
  validateProjectJson,
} = await loadProjectFileModule();

const requiredRoots = [
  "schema", "version", "createdAt", "updatedAt", "project_format_version",
  "tool_version", "saved_at", "image_folder", "include_subfolders", "document",
  "output", "preview", "import", "captions", "analysis", "analysis_profiles",
  "analysis_ui", "ui", "images",
];

test("shared project file takes precedence and ambiguous older files are not chosen", () => {
  assert.equal(PROJECT_FILE_NAME, "werkhaus_bilddaten.json");
  assert.equal(chooseProjectFileName(["werkhaus_bilddokumentation3.json"]), "werkhaus_bilddokumentation3.json");
  assert.equal(chooseProjectFileName(["werkhaus_bilddokumentation3.json", "werkhaus_bildprojekt.json"]), "ambiguous");
  assert.equal(chooseProjectFileName(["werkhaus_bilddokumentation3.json", PROJECT_FILE_NAME]), "ambiguous");
  assert.equal(chooseProjectFileName(["werkhaus_bilddokumentation3.json", PROJECT_FILE_NAME], true), PROJECT_FILE_NAME);
  assert.equal(isSharedProjectText('{"werkhaus_shared_project":1}'), true);
  assert.equal(isSharedProjectText('{broken'), false);
});

test("saving rejects missing snapshots and external file changes", () => {
  assert.equal(projectFileSnapshotMatches(undefined, null), false);
  assert.equal(projectFileSnapshotMatches(null, null), true);
  assert.equal(projectFileSnapshotMatches(null, "created elsewhere"), false);
  assert.equal(projectFileSnapshotMatches("original", "changed"), false);
  assert.equal(projectFileSnapshotMatches("original", "original"), true);
});

function item(name, extra = {}) {
  return {
    id: name,
    name,
    key: `${name}__key`,
    relativePath: name,
    fullPath: `/project/${name}`,
    size: 100,
    lastModified: 200,
    selected: true,
    visible: true,
    caption: "",
    ...extra,
  };
}

test("new project initializes the established schema and required root fields", () => {
  const project = buildBilddatenProjectFile([item("a.jpg"), item("b.jpg")], "custom");
  project.image_folder = "/project";
  assert.equal(project.schema, PROJECT_SCHEMA);
  for (const key of requiredRoots) assert.ok(Object.hasOwn(project, key), `missing ${key}`);
  assert.deepEqual(project.images.map(({ position }) => position), [1, 2]);
  assert.deepEqual(project.images.map(({ location }) => location), ["001", "002"]);
  assert.deepEqual(project.images.map(({ image_number }) => image_number), ["Bild 001", "Bild 002"]);
  assert.ok(project.analysis_profiles.allgemein);
  assert.equal(project.images[0].caption, "");
});

test("invalid JSON and unknown schemas are rejected without throwing", () => {
  assert.equal(validateProjectJson("{broken").valid, false);
  const unknown = validateProjectJson({ schema: "other.schema", images: [] });
  assert.equal(unknown.valid, false);
  assert.equal(unknown.format, "unknown");
});

test("normalization preserves unknown root and nested fields", () => {
  const parsed = parseBilddatenProjectFile(JSON.stringify({
    schema: PROJECT_SCHEMA,
    version: 1,
    project_format_version: 1,
    images: [],
    customRoot: { retain: true },
    output: { customOutput: "retain" },
  }));
  assert.ok(parsed);
  assert.deepEqual(parsed.projectFile.customRoot, { retain: true });
  assert.equal(parsed.projectFile.output.customOutput, "retain");
});

test("legacy bilddaten payload is normalized to the current project schema", () => {
  const parsed = parseBilddatenProjectFile(JSON.stringify({
    projectType: "WERKHAUS-Bilddaten",
    schemaVersion: 1,
    images: [{ id: "legacy.jpg", filename: "legacy.jpg", caption: "Bestand" }],
  }));
  assert.ok(parsed);
  assert.equal(parsed.format, "legacy");
  assert.equal(parsed.projectFile.schema, PROJECT_SCHEMA);
  assert.equal(parsed.projectFile.images[0].caption, "Bestand");
});

test("WHB schemaVersion 5 images import and export with compatible fields", () => {
  const parsed = parseBilddatenProjectFile(JSON.stringify({
    schemaVersion: 5,
    folder: "/project/Kontakbogen",
    recursive: false,
    sortOrder: "manual",
    showCaption: true,
    showFilename: true,
    useWerkhausJSON: true,
    customProjectField: { keep: true },
    images: [
      {
        order: 0,
        path: "A_IMG_3943.jpg",
        caption: "Revisionslappe mit sichtbaren Wasserschaden",
        captionRuns: [],
        imageNumber: "Bild 001",
        selected: true,
        annotations: [{ type: "marker", x: 0.4, y: 0.6 }],
        customImageField: "erhalten",
      },
      { order: 1, path: "A_IMG_3944.jpg", caption: "siehe Abb 1", imageNumber: "Bild 002" },
    ],
  }));
  assert.ok(parsed);
  assert.equal(parsed.format, "documentation");
  assert.equal(parsed.projectFile.images.length, 2);
  assert.equal(parsed.projectFile.images[0].position, 1);
  assert.equal(parsed.projectFile.images[0].caption, "Revisionslappe mit sichtbaren Wasserschaden");
  assert.deepEqual(parsed.projectFile.images[0].annotations, [{ type: "marker", x: 0.4, y: 0.6 }]);

  const exported = JSON.parse(exportProjectJson(parsed.projectFile));
  assert.equal(exported.schemaVersion, 5);
  assert.equal(exported.images[0].order, 0);
  assert.equal(exported.images[0].path, "A_IMG_3943.jpg");
  assert.equal(exported.images[0].imageNumber, "Bild 001");
  assert.deepEqual(exported.customProjectField, { keep: true });
  assert.equal(exported.images[0].customImageField, "erhalten");
  assert.deepEqual(exported.images[0].annotations, [{ type: "marker", x: 0.4, y: 0.6 }]);
});

test("merge keeps matched captions, analysis, and unmatched project images", () => {
  const project = buildBilddatenProjectFile([
    { ...item("a.jpg"), caption: "Beschriftung A" },
    { ...item("missing.jpg"), caption: "Nicht löschen" },
  ], "custom");
  project.analysis.images["a.jpg"] = {
    image_key: "a.jpg",
    analyses: [{ result: { suggested_caption: "KI" } }],
  };
  const result = mergeFolderImagesWithProject([item("a.jpg"), item("new.jpg")], project);
  assert.equal(result.projectFile.images[0].caption, "Beschriftung A");
  assert.equal(result.projectFile.images[1].fileName, "new.jpg");
  assert.ok(result.projectFile.images.some((image) => image.fileName === "missing.jpg"));
  assert.equal(result.projectFile.analysis.images["a.jpg"].analyses[0].result.suggested_caption, "KI");
  assert.equal(result.matchResult.unmatchedProjectImages.length, 1);
});

test("documentation round trip preserves empty image numbers and false display settings", () => {
  const original = {
    schemaVersion: 5, folder: "/project", outputName: "", showDate: false,
    showTime: false, showCaption: true, showFilename: true,
    images: [{ path: "a.jpg", order: 0, imageNumber: "", selected: true, caption: "Text", brightness: 0.8 }],
  };
  const parsed = parseBilddatenProjectFile(JSON.stringify(original));
  assert.ok(parsed);
  const merged = mergeFolderImagesWithProject([item("a.jpg")], parsed.projectFile);
  const saved = JSON.parse(exportProjectJson(merged.projectFile));
  assert.equal(merged.matchResult.matches.length, 1);
  assert.equal(saved.outputName, "");
  assert.equal(saved.showDate, false);
  assert.equal(saved.images[0].imageNumber, "");
  assert.equal(saved.images[0].caption, "Text");
  assert.equal(saved.images[0].brightness, 0.8);
});

test("round trip retains order, captions, selection, profiles, and analyses", () => {
  const project = buildBilddatenProjectFile([
    { ...item("b.jpg", { selected: false }), caption: "Zweite Datei zuerst" },
    { ...item("a.jpg"), caption: "A-Bild" },
  ], "custom");
  project.analysis.images.a = {
    image_key: "a",
    analyses: [{ result: { suggested_caption: "Vorschlag" } }],
  };
  const roundTrip = parseBilddatenProjectFile(exportProjectJson(project));
  assert.ok(roundTrip);
  assert.deepEqual(roundTrip.projectFile.images.map(({ fileName }) => fileName), ["b.jpg", "a.jpg"]);
  assert.equal(roundTrip.projectFile.images[0].caption, "Zweite Datei zuerst");
  assert.equal(roundTrip.projectFile.images[0].selected, false);
  assert.ok(roundTrip.projectFile.analysis_profiles.allgemein);
  assert.equal(roundTrip.projectFile.analysis.images.a.analyses[0].result.suggested_caption, "Vorschlag");
});

test("duplicate filenames match by relative path before colliding keys", () => {
  const project = buildBilddatenProjectFile([
    { ...item("same.jpg", { relativePath: "north/same.jpg" }), caption: "Nord" },
    { ...item("same.jpg", { relativePath: "south/same.jpg" }), caption: "Süd" },
  ], "custom");
  const items = [
    item("same.jpg", { relativePath: "south/same.jpg" }),
    item("same.jpg", { relativePath: "north/same.jpg" }),
  ];
  const matches = matchProjectImagesToItems(project, items);
  assert.equal(matches.matches.length, 2);
  assert.equal(matches.matches[0].itemIndex, 1);
  assert.equal(matches.matches[0].image.caption, "Nord");
  assert.equal(matches.matches[1].itemIndex, 0);
});


test("duplicate filenames use file metadata before a colliding key", () => {
  const project = buildBilddatenProjectFile([
    { ...item("same.jpg", { relativePath: "", size: 101, lastModified: 201 }), caption: "Nord" },
    { ...item("same.jpg", { relativePath: "", size: 202, lastModified: 302 }), caption: "Süd" },
  ], "custom");
  const items = [
    item("same.jpg", { relativePath: "", size: 202, lastModified: 302 }),
    item("same.jpg", { relativePath: "", size: 101, lastModified: 201 }),
  ];
  const matches = matchProjectImagesToItems(project, items);
  assert.equal(matches.matches.length, 2);
  assert.equal(matches.matches[0].itemIndex, 1);
  assert.equal(matches.matches[1].itemIndex, 0);
});

test("ambiguous duplicates without a stable path remain unmatched", () => {
  const project = buildBilddatenProjectFile([
    { ...item("same.jpg", { relativePath: "", fullPath: "/project/same.jpg" }), caption: "Nord" },
    { ...item("same.jpg", { relativePath: "", fullPath: "/project/same.jpg" }), caption: "Süd" },
  ], "custom");
  const items = [
    item("same.jpg", { relativePath: "", fullPath: "/project/same.jpg" }),
    item("same.jpg", { relativePath: "", fullPath: "/project/same.jpg" }),
  ];
  const matches = matchProjectImagesToItems(project, items);
  assert.equal(matches.matches.length, 0);
  assert.equal(matches.unmatchedProjectImages.length, 2);
  assert.equal(matches.unmatchedItemIndexes.length, 2);
});

test("native folder picker requests read and write access for autosave", async () => {
  const taskpaneSource = await readFile(taskpaneSourceUrl, "utf8");
  assert.match(taskpaneSource, /nativeDirPicker\(\{\s*mode:\s*"readwrite"\s*\}\)/);
  assert.doesNotMatch(taskpaneSource, /nativeDirPicker\(\)/);
  assert.match(taskpaneSource, /projectAutoSaveRevision\s*\+=\s*1/);
  assert.match(taskpaneSource, /projectAutoSaveRevision\s*!==\s*saveRevision/);
  assert.match(taskpaneSource, /Weitere Änderungen werden ebenfalls gespeichert/);
  assert.match(taskpaneSource, /const saveFolderHandle = currentFolderHandle/);
  assert.match(taskpaneSource, /currentFolderHandle !== saveFolderHandle/);
});
