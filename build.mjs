import { cp, mkdir, readFile, readdir, rm, writeFile } from "node:fs/promises";
import { build } from "esbuild";
import path from "node:path";

const root = process.cwd();
const out = path.join(root, "dist");
const copy = (from, to) => cp(path.join(root, from), path.join(out, to), { recursive: true });

await rm(out, { recursive: true, force: true });
await mkdir(path.join(out, "assets"), { recursive: true });
await mkdir(path.join(out, "assets/lang"), { recursive: true });
await mkdir(path.join(out, "assets/tess-core"), { recursive: true });
await copy("index.html", "index.html");
await copy("documents.html", "documents.html");
await copy("sw.js", "sw.js");

await build({
  entryPoints: ["src/converter.js"],
  outfile: path.join(out, "assets/converter.js"),
  bundle: true,
  format: "esm",
  target: ["es2022"],
  minify: true,
  sourcemap: false
});

await copy("node_modules/pdfjs-dist/legacy/build/pdf.worker.min.mjs", "assets/pdf.worker.min.mjs");
await copy("node_modules/pdfjs-dist/cmaps", "assets/cmaps");
await copy("node_modules/pdfjs-dist/standard_fonts", "assets/standard_fonts");
await copy("node_modules/tesseract.js/dist/worker.min.js", "assets/tesseract-worker.min.js");
for (const variant of ["-lstm", "-simd-lstm", "-relaxedsimd-lstm"]) {
  for (const extension of [".wasm.js", ".wasm"]) {
    const file = `tesseract-core${variant}${extension}`;
    await copy(`node_modules/tesseract.js-core/${file}`, `assets/tess-core/${file}`);
  }
}
await copy("node_modules/@tesseract.js-data/chi_sim/4.0.0_best_int/chi_sim.traineddata.gz", "assets/lang/chi_sim.traineddata.gz");
await copy("node_modules/@tesseract.js-data/eng/4.0.0_best_int/eng.traineddata.gz", "assets/lang/eng.traineddata.gz");

const licenseSections = [];
async function collectLicenses(directory) {
  for (const entry of await readdir(directory, { withFileTypes: true })) {
    if (!entry.isDirectory()) continue;
    const packagePath = path.join(directory, entry.name);
    if (entry.name.startsWith("@")) {
      await collectLicenses(packagePath);
      continue;
    }
    let metadata;
    try {
      metadata = JSON.parse(await readFile(path.join(packagePath, "package.json"), "utf8"));
    } catch {
      continue;
    }
    const files = await readdir(packagePath);
    const licenseFile = files.find(file => /^licen[cs]e(?:\.|$)/i.test(file) || /^copying(?:\.|$)/i.test(file));
    const licenseText = licenseFile
      ? await readFile(path.join(packagePath, licenseFile), "utf8")
      : `License declared by package metadata: ${metadata.license || "not specified"}.`;
    licenseSections.push(`## ${metadata.name}@${metadata.version}\n\n${licenseText.trim()}`);
    if (files.includes("node_modules")) await collectLicenses(path.join(packagePath, "node_modules"));
  }
}
await collectLicenses(path.join(root, "node_modules"));
await writeFile(
  path.join(out, "THIRD_PARTY_NOTICES.md"),
  `# Third-party notices\n\n${licenseSections.sort().join("\n\n---\n\n")}\n`
);
async function listFiles(directory, prefix = "") {
  const paths = [];
  for (const entry of await readdir(directory, { withFileTypes: true })) {
    const relative = path.posix.join(prefix, entry.name);
    if (entry.isDirectory()) paths.push(...await listFiles(path.join(directory, entry.name), relative));
    else paths.push(`./assets/${relative}`);
  }
  return paths;
}
await writeFile(path.join(out, "offline-assets.json"), JSON.stringify(await listFiles(path.join(out, "assets"))));
console.log("Built offline app in dist/");
