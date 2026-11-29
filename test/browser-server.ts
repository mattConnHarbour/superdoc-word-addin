import { readFile } from "node:fs/promises";
import { createServer } from "node:https";
import path from "node:path";
import { getRequestListener } from "@hono/node-server";
import { createApp } from "../src/server/app.js";

const directory = process.env.REFERENCE_TEST_TLS_DIR;
if (!directory) throw new Error("The browser verification must supply its own temporary TLS directory.");
createServer({ cert: await readFile(path.join(directory, "localhost.crt")), key: await readFile(path.join(directory, "localhost.key")) }, getRequestListener(createApp(undefined).fetch)).listen(3000, "127.0.0.1", () => console.log("REFERENCE_TEST_READY"));
