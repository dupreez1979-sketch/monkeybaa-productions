// Reads the tagged production folders from the Monkey Baa SharePoint Documents library
// (Folder type = Production or Creative development) and rewrites site/data.js.
// Runs hourly from GitHub Actions with a read-only Entra app (Sites.Selected, read on one site).
import { readFile, writeFile } from "node:fs/promises";

const { TENANT_ID, CLIENT_ID, CLIENT_SECRET } = process.env;
if (!TENANT_ID || !CLIENT_ID || !CLIENT_SECRET) { console.error("Missing TENANT_ID, CLIENT_ID or CLIENT_SECRET"); process.exit(1); }
const SITE = "monkeybaa.sharepoint.com:/sites/MonkeyBaaTheatreCo";
const ROOT = "Productions";
const MAX_DEPTH = 3; // Productions/2027/Show, Productions/_PRODUCTIONS_ARCHIVE/2018/Show
const STATUS = { "Completed": "c", "Planned": "p", "Not going ahead": "n" };
const OUT = new URL("../site/data.js", import.meta.url);
const LINKS_OUT = new URL("../site/links.js", import.meta.url);

async function token() {
  const r = await fetch(`https://login.microsoftonline.com/${TENANT_ID}/oauth2/v2.0/token`, {
    method: "POST",
    body: new URLSearchParams({ client_id: CLIENT_ID, client_secret: CLIENT_SECRET, scope: "https://graph.microsoft.com/.default", grant_type: "client_credentials" }),
  });
  const j = await r.json();
  if (!j.access_token) throw new Error("Token request failed: " + (j.error_description || r.status));
  return j.access_token;
}

const tk = await token();
async function g(url) {
  const r = await fetch(url.startsWith("http") ? url : "https://graph.microsoft.com/v1.0" + url, { headers: { Authorization: "Bearer " + tk } });
  if (!r.ok) throw new Error(`${r.status} ${url}: ${(await r.text()).slice(0, 300)}`);
  return r.json();
}

const site = await g(`/sites/${SITE}?$select=id`);
const drive = await g(`/sites/${site.id}/drive?$select=id,name`);
const root = await g(`/drives/${drive.id}/root:/${ROOT}?$select=id,name`);

const rows = [];
async function walk(itemId, depth) {
  let url = `/drives/${drive.id}/items/${itemId}/children?$top=200&$select=id,name,folder,webUrl` +
    `&$expand=listItem($select=id;$expand=fields($select=FolderType,ProductionTitle,ProductionYear,ProductionStatus))`;
  while (url) {
    const page = await g(url);
    for (const it of page.value) {
      if (!it.folder) continue;
      const f = (it.listItem && it.listItem.fields) || {};
      if (f.FolderType === "Production" || f.FolderType === "Creative development") {
        const year = parseInt(f.ProductionYear, 10);
        const title = (f.ProductionTitle || it.name).trim();
        if (!year) { console.warn(`Skipped (no Production year): ${it.webUrl}`); continue; }
        rows.push([title, year, f.FolderType === "Creative development" ? 1 : 0, it.webUrl, STATUS[f.ProductionStatus] || "c"]);
      } else if (!f.FolderType && depth < MAX_DEPTH) {
        await walk(it.id, depth + 1); // untagged year or archive folder: look inside
      }
    }
    url = page["@odata.nextLink"];
  }
}
await walk(root.id, 1);

if (rows.length < 10) { console.error(`Only ${rows.length} tagged folders found; leaving data.js unchanged as a safety check.`); process.exit(1); }
rows.sort((a, b) => b[1] - a[1] || a[0].localeCompare(b[0]) || a[3].localeCompare(b[3]));
const out = "// [title, year, creativeDevelopment(0/1), folderUrl, status: c=Completed, p=Planned, n=Not going ahead]\n" +
  "// Generated hourly from SharePoint folder tags by scripts/sync.mjs. Do not edit by hand.\n" +
  "window.PRODUCTIONS=" + JSON.stringify(rows) + ";\n";
const prev = await readFile(OUT, "utf8").catch(() => "");
if (prev === out) console.log(`No change (${rows.length} folders).`);
else { await writeFile(OUT, out); console.log(`Updated data.js (${rows.length} folders).`); }

// Handy links: SharePoint list "Handy links" (Title, Link, Category, Order, Show)
try {
  let url = `/sites/${site.id}/lists/Handy links/items?$expand=fields($select=Title,HLink,HCategory,HOrder,HShow)&$top=200`;
  const links = [];
  while (url) {
    const page = await g(url);
    for (const it of page.value) {
      const f = it.fields || {};
      const u = f.HLink && (f.HLink.Url || f.HLink);
      if (f.HShow === false || !f.Title || !u) continue;
      links.push([f.HOrder ?? 9999, f.HCategory || "Other", f.Title.trim(), u]);
    }
    url = page["@odata.nextLink"];
  }
  links.sort((a, b) => a[0] - b[0] || a[2].localeCompare(b[2]));
  const lout = "// [category, title, url]. Generated hourly from the SharePoint list \"Handy links\" by scripts/sync.mjs.\n" +
    "window.HANDY_LINKS=" + JSON.stringify(links.map(l => l.slice(1))) + ";\n";
  const lprev = await readFile(LINKS_OUT, "utf8").catch(() => "");
  if (!links.length) console.warn("Handy links list is empty; leaving links.js unchanged.");
  else if (lprev === lout) console.log(`Handy links: no change (${links.length}).`);
  else { await writeFile(LINKS_OUT, lout); console.log(`Handy links: updated (${links.length}).`); }
} catch (e) { console.warn("Handy links not synced: " + e.message); }
