// Usage: node scripts/import-menu.mjs path/to/menu.xlsx
// Writes the Excel menu into public/data/demo-menu.json (the built-in menu).
import { readFileSync, writeFileSync } from 'node:fs';
import * as XLSX from 'xlsx';

const TABS = { categories: 'Categories', items: 'Food Items', packages: 'Catering Packages', settings: 'Business Settings' };
const ID = { categories: 'category_id', items: 'item_id', packages: 'package_id', settings: 'setting_key' };

const file = process.argv[2];
if (!file) throw new Error('Give the path to the .xlsx file.');
const wb = XLSX.read(readFileSync(file));
const norm = (h) => String(h).trim().toLowerCase().replace(/\s+/g, '_');

const data = {};
for (const [key, tab] of Object.entries(TABS)) {
  const name = wb.SheetNames.find((n) => n.trim().toLowerCase() === tab.toLowerCase());
  if (!name) throw new Error(`Missing tab "${tab}".`);
  data[key] = XLSX.utils
    .sheet_to_json(wb.Sheets[name], { defval: '', raw: false })
    .map((r) => Object.fromEntries(Object.entries(r).map(([h, v]) => [norm(h), String(v ?? '').trim()])))
    .filter((r) => r[ID[key]])
    .map((r) => (key !== 'settings' && !r.status ? { ...r, status: 'active' } : r));
}

const cats = new Set(data.categories.map((c) => c.category_id));
const bad = data.items.filter((i) => !cats.has(i.category_id));
if (bad.length) throw new Error(`Dishes with an unknown section: ${bad.map((i) => i.item_id).join(', ')}`);

writeFileSync('public/data/demo-menu.json', JSON.stringify({ ok: true, data }, null, 1) + '\n');
console.log(`${data.categories.length} sections, ${data.items.length} dishes, ${data.packages.length} set menus written.`);
