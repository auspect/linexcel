import { build } from "vite";
import { readFile, writeFile } from "node:fs/promises";
import { resolve, dirname } from "node:path";
import { fileURLToPath } from "node:url";

const root = dirname(fileURLToPath(import.meta.url));
const output = resolve(root, "../src/linexcel/assets");
const checking = process.argv.includes("--check");
// A report leaves with its reader: the licences of its libraries go with it.
const notices = (await readFile(resolve(root, "../THIRD_PARTY_NOTICES.md"), "utf-8"))
  .replaceAll("\r\n", "\n")
  .replaceAll("*/", "* /");
// The application, and the report of `linexcel analyze` with the graph alone.
const bundles = [
  { entry: "src/graph.jsx", name: "LinexcelGraph", file: "app-graph" },
  { entry: "src/report.js", name: "LinexcelReport", file: "report-graph" },
];
for (const { entry, name, file } of bundles) {
  const result = await build({
    configFile: false,
    root,
    logLevel: "warn",
    define: { "process.env.NODE_ENV": '"production"' },
    build: {
      write: false,
      minify: true,
      target: "es2022",
      lib: {
        entry: resolve(root, entry),
        name,
        formats: ["iife"],
        fileName: () => `${file}.js`,
        cssFileName: file,
      },
      rollupOptions: { output: { inlineDynamicImports: true } },
    },
  });
  for (const made of (Array.isArray(result) ? result : [result]).flatMap(
    (item) => item.output,
  )) {
    const licensed = made.fileName === "report-graph.js" ? `/*\n${notices}*/\n` : "";
    const bytes = Buffer.from(
      made.type === "asset" ? made.source : licensed + made.code,
    );
    const path = resolve(output, made.fileName);
    if (!checking) await writeFile(path, bytes);
    else if (!bytes.equals(await readFile(path)))
      throw new Error(
        `${made.fileName} is stale: run npm ci && npm run build in frontend/`,
      );
  }
}
console.log(
  checking
    ? "Committed frontend bundles match their sources."
    : "Offline frontend bundles built.",
);
