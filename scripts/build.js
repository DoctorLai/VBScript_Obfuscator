import { execFileSync } from "node:child_process";
import { copyFile } from "node:fs/promises";
import { env } from "node:process";
import { buildSite } from "./build-site.js";

const version = execFileSync(
  "git",
  ["show", "-s", "--abbrev=7", "--format=%cs (%h)", "HEAD"],
  { encoding: "utf8" },
).trim();

await buildSite("docs/index.html", "dist", version, env);
await copyFile("docs/sitemap.xml", "dist/sitemap.xml");
