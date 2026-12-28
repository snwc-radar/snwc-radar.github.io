// Runs on GitHub Actions (.github/workflows/scrape.yml). Scrapes the sources that overseas
// servers can open (kpang, holt) into data/web.json. The rest is tools/local-scrape.mjs.
import { readFileSync, writeFileSync, existsSync } from "node:fs";
import { dirname, join } from "node:path";
import { fileURLToPath } from "node:url";
import { scrapeAll, stampFirstSeen, todayKST } from "../netlify/lib/scrape.mjs";

const SOURCES = ["kpang", "holt"];
const FILE = join(dirname(fileURLToPath(import.meta.url)), "..", "data", "web.json");

const today = todayKST();
const prev = existsSync(FILE) ? JSON.parse(readFileSync(FILE, "utf8")) : { items: [] };
const known = Object.fromEntries(prev.items.map((p) => [p.url, p]));

const { items, errors } = await scrapeAll(today, { known, budgetMs: 90000, only: SOURCES });

// A source that failed keeps its earlier items until they expire.
const merged = new Map();
for (const p of prev.items) if (p.end >= today && SOURCES.includes(p.source)) merged.set(p.url, p);
for (const list of Object.values(items)) for (const p of list) merged.set(p.url, stampFirstSeen(p, known, today));
const list = [...merged.values()].sort((a, b) => (a.source + a.url < b.source + b.url ? -1 : 1));

console.log("scraped", Object.fromEntries(Object.entries(items).map(([k, v]) => [k, v.length])), "kept", list.length, "errors", errors);

if (Object.keys(items).length) {
  writeFileSync(FILE, JSON.stringify({ updatedAt: new Date().toISOString(), date: today, items: list, errors }, null, 1) + "\n", "utf8");
}
// Fail the run after saving, so GitHub reports a source that stopped working.
if (Object.keys(errors).length) process.exitCode = 1;
