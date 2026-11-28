// Syncs catalog.json + design-packs/ data files from the repo root into
// site/data/ and site/public/previews/ so the Next.js build is self-contained.
// Runs as a prebuild step. Safe to run repeatedly. If the repo root is not
// present (e.g. site/ deployed standalone), it leaves the existing bundle.
import fs from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const SITE_DIR = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");
const REPO_ROOT = path.resolve(SITE_DIR, "..");
const SRC_CATALOG = path.join(REPO_ROOT, "catalog.json");
const SRC_PACKS = path.join(REPO_ROOT, "design-packs");
const DATA_DIR = path.join(SITE_DIR, "data");
const DATA_PACKS = path.join(DATA_DIR, "design-packs");
const PREVIEWS = path.join(SITE_DIR, "public", "previews");
const TEMPLATES = path.join(SITE_DIR, "public", "templates");

if (!fs.existsSync(SRC_CATALOG) || !fs.existsSync(SRC_PACKS)) {
  console.log("[sync-data] repo root data not found — using existing site/data bundle");
  process.exit(0);
}

fs.mkdirSync(DATA_PACKS, { recursive: true });
fs.mkdirSync(PREVIEWS, { recursive: true });
fs.mkdirSync(TEMPLATES, { recursive: true });

fs.copyFileSync(SRC_CATALOG, path.join(DATA_DIR, "catalog.json"));

// Publish gate: only packs listed in catalog.json are synced (needs_review packs
// that exist in design-packs/ but are not in the catalog must never ship).
const catalogSlugs = new Set(
  JSON.parse(fs.readFileSync(SRC_CATALOG, "utf8")).packs.map((p) => p.slug)
);
const slugs = fs
  .readdirSync(SRC_PACKS, { withFileTypes: true })
  .filter((d) => d.isDirectory() && catalogSlugs.has(d.name))
  .map((d) => d.name);

const slugSet = new Set(slugs);
const trackOf = new Map(
  JSON.parse(fs.readFileSync(SRC_CATALOG, "utf8")).packs.map((p) => [p.slug, p.track])
);

// Prune stale entries (packs that were dropped from design-packs/)
// 1) site/data/design-packs/{slug}/ directories
if (fs.existsSync(DATA_PACKS)) {
  for (const entry of fs.readdirSync(DATA_PACKS, { withFileTypes: true })) {
    if (entry.isDirectory() && !slugSet.has(entry.name)) {
      fs.rmSync(path.join(DATA_PACKS, entry.name), { recursive: true, force: true });
      console.log(`[sync-data] pruned data/${entry.name}`);
    }
  }
}
// 2) site/public/previews/{slug}.png + site/public/previews/{slug}/ directories
if (fs.existsSync(PREVIEWS)) {
  for (const entry of fs.readdirSync(PREVIEWS, { withFileTypes: true })) {
    const name = entry.name;
    if (entry.isDirectory()) {
      if (!slugSet.has(name)) {
        fs.rmSync(path.join(PREVIEWS, name), { recursive: true, force: true });
        console.log(`[sync-data] pruned previews/${name}/`);
      }
    } else if (entry.isFile() && /\.(png|webp)$/.test(name)) {
      const slug = name.replace(/\.(png|webp)$/, "");
      if (!slugSet.has(slug)) {
        fs.rmSync(path.join(PREVIEWS, name), { force: true });
        console.log(`[sync-data] pruned previews/${name}`);
      }
    }
  }
}

// 3) site/public/templates/{slug}.pptx
for (const entry of fs.readdirSync(TEMPLATES, { withFileTypes: true })) {
  if (entry.isFile() && entry.name.endsWith(".pptx") && !slugSet.has(entry.name.slice(0, -5))) {
    fs.rmSync(path.join(TEMPLATES, entry.name), { force: true });
    console.log(`[sync-data] pruned templates/${entry.name}`);
  }
}

// 4) site/public/templates/web/{slug}/index.html (web v5 live demo + download)
const WEB_TEMPLATES = path.join(TEMPLATES, "web");
fs.mkdirSync(WEB_TEMPLATES, { recursive: true });
for (const entry of fs.readdirSync(WEB_TEMPLATES, { withFileTypes: true })) {
  if (entry.isDirectory() && !slugSet.has(entry.name)) {
    fs.rmSync(path.join(WEB_TEMPLATES, entry.name), { recursive: true, force: true });
    console.log(`[sync-data] pruned templates/web/${entry.name}/`);
  }
}

// 5) site/public/templates/deck/{slug}/index.html (HTML 발표 live deck + download)
const DECK_TEMPLATES = path.join(TEMPLATES, "deck");
fs.mkdirSync(DECK_TEMPLATES, { recursive: true });
for (const entry of fs.readdirSync(DECK_TEMPLATES, { withFileTypes: true })) {
  if (entry.isDirectory() && !slugSet.has(entry.name)) {
    fs.rmSync(path.join(DECK_TEMPLATES, entry.name), { recursive: true, force: true });
    console.log(`[sync-data] pruned templates/deck/${entry.name}/`);
  }
}

for (const slug of slugs) {
  const srcDir = path.join(SRC_PACKS, slug);
  const dstDir = path.join(DATA_PACKS, slug);
  fs.mkdirSync(dstDir, { recursive: true });
  for (const file of ["prompt.md", "tokens.json", "meta.yaml"]) {
    const src = path.join(srcDir, file);
    if (fs.existsSync(src)) fs.copyFileSync(src, path.join(dstDir, file));
  }
  // preview: png (legacy) or webp (v5). Keep only the extension the pack ships.
  for (const ext of ["png", "webp"]) {
    const preview = path.join(srcDir, `preview.${ext}`);
    const out = path.join(PREVIEWS, `${slug}.${ext}`);
    if (fs.existsSync(preview)) fs.copyFileSync(preview, out);
    else fs.rmSync(out, { force: true });
  }
  // v5: editable native template, served for direct download
  const tpl = path.join(srcDir, "template.pptx");
  if (fs.existsSync(tpl)) fs.copyFileSync(tpl, path.join(TEMPLATES, `${slug}.pptx`));
  // web v5: single-file HTML template
  const htmlTpl = path.join(srcDir, "template", "index.html");
  const isDeck = trackOf.get(slug) === "deck";
  const webOut = path.join(WEB_TEMPLATES, slug);
  const deckOut = path.join(DECK_TEMPLATES, slug);
  const myOut = isDeck ? deckOut : webOut;
  const otherOut = isDeck ? webOut : deckOut;
  fs.rmSync(otherOut, { recursive: true, force: true });
  if (fs.existsSync(htmlTpl)) {
    fs.mkdirSync(myOut, { recursive: true });
    fs.copyFileSync(htmlTpl, path.join(myOut, "index.html"));
  } else {
    fs.rmSync(myOut, { recursive: true, force: true });
  }
  // premium packs: copy detail-page renders into public/previews/{slug}/NN-id.png
  const pagesSrc = path.join(srcDir, "pages");
  if (fs.existsSync(pagesSrc) && fs.statSync(pagesSrc).isDirectory()) {
    const pagesDst = path.join(PREVIEWS, slug);
    fs.rmSync(pagesDst, { recursive: true, force: true }); // drop stale renders (e.g. png -> webp)
    fs.mkdirSync(pagesDst, { recursive: true });
    for (const file of fs.readdirSync(pagesSrc)) {
      if (/\.(png|webp)$/.test(file)) {
        fs.copyFileSync(path.join(pagesSrc, file), path.join(pagesDst, file));
      }
    }
  }
}

console.log(`[sync-data] synced ${slugs.length} packs into site/data/`);
