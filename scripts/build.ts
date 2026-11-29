import { cp, mkdir, writeFile } from "node:fs/promises";
import { build } from "esbuild";
import { createRequire } from "node:module";
import path from "node:path";
import { htmlTaskMap, jsonTaskMap, markdownTaskMap, readTaskMap } from "./task-map.js";

await mkdir("dist/ui", { recursive: true });
await build({
  entryPoints: { taskpane: "src/taskpane/taskpane.ts", reference: "src/reference/reference.ts", "task-map": "src/reference/task-map.ts" },
  outdir: "dist/ui",
  bundle: true,
  format: "esm",
  platform: "browser",
  target: "es2022",
  minify: true,
  legalComments: "none",
  splitting: true,
  loader: { ".woff": "file", ".woff2": "file", ".ttf": "file", ".svg": "file", ".png": "file" },
});
await build({ entryPoints: ["src/reference/reference.css"], outfile: "dist/ui/reference.css", bundle: true, minify: true, loader: { ".woff": "file", ".woff2": "file", ".ttf": "file", ".svg": "file", ".png": "file" } });
await cp("src/taskpane/taskpane.html", "dist/ui/taskpane.html");
await cp("src/reference/reference.html", "dist/ui/reference.html");
const taskMap = await readTaskMap();
await writeFile("dist/ui/task-map.html",htmlTaskMap(taskMap));
await writeFile("dist/ui/task-map.json",JSON.stringify(jsonTaskMap(taskMap),null,2)+"\n");
await writeFile("dist/ui/OFFICEJS-TASK-MAP.md",markdownTaskMap(taskMap));
for(const name of ["NATIVE-WORD-QUALIFICATION.md","native-word-proof.json"]) await cp(`docs/${name}`,`dist/ui/${name}`);
await cp("src/reference/task-map.css","dist/ui/task-map.css");
await mkdir("dist/ui/recipes",{recursive:true});
for(const name of ["sdk.ts","office.ts"]) await cp(`src/recipes/${name}`,`dist/ui/recipes/${name}`);
await cp("assets", "dist/ui/assets", { recursive: true });
// esbuild does not rewrite package-owned new URL(..., import.meta.url)
// worker assets. Keep the pinned engine's own worker files at those URLs.
const editorRequire = createRequire(import.meta.resolve("superdoc"));
const engineDirectory = path.dirname(editorRequire.resolve("@superdoc/docx-engine/package.json"));
await cp(path.join(engineDirectory, "dist/assets"), "dist/ui/assets", { recursive: true });
await cp("manifest.xml", "dist/ui/manifest.xml");
