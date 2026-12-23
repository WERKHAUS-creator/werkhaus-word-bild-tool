const fs = require("fs");

const packagePath = "package.json";
const lockPath = "package-lock.json";
const packageJson = JSON.parse(fs.readFileSync(packagePath, "utf8"));
const lock = JSON.parse(fs.readFileSync(lockPath, "utf8"));
const current = packageJson.version;
const parts = current.match(/^(\d+)\.(\d+)\.(\d+)\.(\d+)$/);
if (!parts) throw new Error(`Unerwartetes Versionsformat: ${current}`);
if (lock.version !== current || lock.packages?.[""]?.version !== current) {
  throw new Error("Paket und Sperrdatei haben unterschiedliche Versionen.");
}
const year = String(new Date().getFullYear()).slice(-2);
const next = `${year}.${parts[2]}.${parts[3]}.${Number(parts[4]) + 1}`;
const display = (version) => { const p = version.split("."); return `${p[0]}.${p[3]}`; };

function replaceExactly(path, oldValue, newValue, expectedCount = 1) {
  const original = fs.readFileSync(path, "utf8");
  const count = original.split(oldValue).length - 1;
  if (count !== expectedCount) {
    throw new Error(`${path}: Versionsstelle erwartet ${expectedCount} Mal, gefunden ${count} Mal.`);
  }
  return { path, content: original.split(oldValue).join(newValue) };
}

// Alle Textdateien zuerst prüfen, bevor irgendeine Version geändert wird.
const updates = [
  replaceExactly("manifest.dev.xml", `<Version>${current}</Version>`, `<Version>${next}</Version>`),
  replaceExactly("manifest.xml", `<Version>${current}</Version>`, `<Version>${next}</Version>`),
  replaceExactly("src/taskpane/projectFile.ts", `const DEFAULT_TOOL_VERSION = "${current}";`, `const DEFAULT_TOOL_VERSION = "${next}";`),
  replaceExactly("src/support/support.html", `Version ${display(current)}`, `Version ${display(next)}`, 2),
];
packageJson.version = next;
lock.version = next;
lock.packages[""].version = next;
updates.push({ path: packagePath, content: `${JSON.stringify(packageJson, null, 2)}\n` });
updates.push({ path: lockPath, content: `${JSON.stringify(lock, null, 2)}\n` });
for (const update of updates) fs.writeFileSync(update.path, update.content);
console.log(`Version ${current} → ${next}`);
