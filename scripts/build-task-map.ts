import { writeFile } from "node:fs/promises";
import { markdownTaskMap, readTaskMap } from "./task-map.js";
await writeFile("docs/OFFICEJS-TASK-MAP.md", markdownTaskMap(await readTaskMap()));
