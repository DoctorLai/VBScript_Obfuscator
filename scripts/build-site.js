import { mkdir, readFile, writeFile } from "node:fs/promises";
import { join } from "node:path";

function adSenseTag(settings) {
  const enabled = settings.ADSENSE_ENABLED || "true";
  if (enabled === "false") return "";
  if (enabled !== "true") {
    throw new Error("ADSENSE_ENABLED must be true or false");
  }

  const client = settings.ADSENSE_CLIENT_ID || "ca-pub-5311181282559050";
  if (!/^ca-pub-\d{16}$/.test(client)) {
    throw new Error("ADSENSE_CLIENT_ID must be ca-pub- followed by 16 digits");
  }
  return `<script async src="https://pagead2.googlesyndication.com/pagead/js/adsbygoogle.js?client=${client}" crossorigin="anonymous"></script>`;
}

export async function buildSite(
  templatePath,
  outputDirectory,
  version,
  settings = {},
) {
  if (!/^\d{4}-\d{2}-\d{2} \([a-f0-9]{7,40}\)$/.test(version)) {
    throw new Error("Expected a Git commit date and abbreviated hash");
  }

  const template = await readFile(templatePath, "utf8");
  const parts = template.split("{{VERSION}}");
  if (parts.length !== 2) {
    throw new Error(`${templatePath} must contain exactly one version marker`);
  }

  const html = parts
    .join(version)
    .replace("<!-- ADSENSE -->", adSenseTag(settings));
  await mkdir(outputDirectory, { recursive: true });
  await writeFile(join(outputDirectory, "index.html"), html);
}
