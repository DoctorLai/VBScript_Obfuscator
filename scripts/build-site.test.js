import { mkdtemp, readFile, rm, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { afterEach, beforeEach, expect, it } from "vitest";
import { buildSite } from "./build-site.js";

const version = "2026-07-13 (054ffe1)";
let directory;
let output;

beforeEach(async () => {
  directory = await mkdtemp(join(tmpdir(), "vbscript-docs-"));
  output = join(directory, "site");
});

afterEach(async () => {
  await rm(directory, { recursive: true });
});

async function render(settings) {
  await buildSite("docs/index.html", output, version, settings);
  return readFile(join(output, "index.html"), "utf8");
}

it("builds the documentation with the supplied revision in the footer", async () => {
  const page = await render();
  expect(page).toContain("cscript.exe //nologo");
  expect(page).toContain(`Version: ${version}`);
  expect(page).not.toContain("{{VERSION}}");
});

it("loads the shared Analytics tag and default AdSense client once", async () => {
  const page = await render({ ADSENSE_ENABLED: "", ADSENSE_CLIENT_ID: "" });
  expect(page.match(/<script\b[^>]*>/g)).toEqual([
    '<script async src="https://doctorlai.github.io/ga.js">',
    '<script async src="https://pagead2.googlesyndication.com/pagead/js/adsbygoogle.js?client=ca-pub-5311181282559050" crossorigin="anonymous">',
  ]);
});

it("omits AdSense without disabling Analytics", async () => {
  const page = await render({ ADSENSE_ENABLED: "false" });
  expect(page).not.toContain("adsbygoogle.js");
  expect(page).toContain("https://doctorlai.github.io/ga.js");
});

it("uses the configured publisher instead of the default", async () => {
  const page = await render({
    ADSENSE_ENABLED: "true",
    ADSENSE_CLIENT_ID: "ca-pub-1234567890123456",
  });
  expect(page).toContain("adsbygoogle.js?client=ca-pub-1234567890123456");
  expect(page).not.toContain("ca-pub-5311181282559050");
});

it.each([
  ["ADSENSE_ENABLED", "maybe"],
  ["ADSENSE_CLIENT_ID", 'ca-pub-1234567890123456" invalid="'],
])("rejects invalid %s before writing the page", async (key, value) => {
  await expect(render({ [key]: value })).rejects.toThrow(key);
});

it.each(["No marker", "{{VERSION}}{{VERSION}}"])(
  "rejects an incorrectly marked template: %s",
  async (contents) => {
    const template = join(directory, "index.html");
    await writeFile(template, contents);
    await expect(buildSite(template, output, version)).rejects.toThrow(
      "exactly one version marker",
    );
  },
);

it("rejects an unsafe version string instead of inserting it into HTML", async () => {
  await expect(
    buildSite("docs/index.html", output, "<unexpected>"),
  ).rejects.toThrow("commit date and abbreviated hash");
});
