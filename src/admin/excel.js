// Excel download/upload for the whole menu. Loaded only when used.

export const SHEET_TABS = {
  categories: {
    name: 'Categories',
    columns: ['category_id', 'category_name', 'category_name_te', 'category_description', 'category_description_te', 'display_order', 'status', 'category_image'],
  },
  items: {
    name: 'Food Items',
    columns: ['item_id', 'item_name', 'item_name_te', 'category_id', 'description', 'description_te', 'food_type', 'featured', 'display_order', 'status', 'price', 'price_unit', 'image_url'],
  },
  packages: {
    name: 'Catering Packages',
    columns: ['package_id', 'package_name', 'package_name_te', 'inclusions', 'minimum_guests', 'description', 'display_order', 'status', 'price_per_person', 'image_url'],
  },
  settings: {
    name: 'Business Settings',
    columns: ['setting_key', 'setting_value'],
  },
};

export async function downloadExcel(data) {
  const XLSX = await import('xlsx');
  const wb = XLSX.utils.book_new();
  Object.entries(SHEET_TABS).forEach(([key, tab]) => {
    const rows = (data[key] || []).map((r) => Object.fromEntries(tab.columns.map((c) => [c, r[c] ?? ''])));
    const ws = XLSX.utils.json_to_sheet(rows, { header: tab.columns });
    ws['!cols'] = tab.columns.map((c) => ({ wch: /description|inclusions|setting_value/.test(c) ? 50 : c.endsWith('_te') || c.endsWith('name') ? 28 : 14 }));
    XLSX.utils.book_append_sheet(wb, ws, tab.name);
  });
  const date = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(wb, `Lakshmi Hasini Menu ${date}.xlsx`);
}

const norm = (h) => String(h).trim().toLowerCase().replace(/\s+/g, '_');

export async function readExcel(file) {
  const XLSX = await import('xlsx');
  const wb = XLSX.read(await file.arrayBuffer());
  const out = {};
  Object.entries(SHEET_TABS).forEach(([key, tab]) => {
    const name = wb.SheetNames.find((n) => n.trim().toLowerCase() === tab.name.toLowerCase());
    if (!name) {
      if (key !== 'settings') throw new Error(`The file has no “${tab.name}” tab.`);
      return;
    }
    const rows = XLSX.utils.sheet_to_json(wb.Sheets[name], { defval: '', raw: false });
    const idKey = tab.columns[0];
    out[key] = rows
      .map((r) => {
        const row = {};
        Object.entries(r).forEach(([h, v]) => {
          row[norm(h)] = String(v ?? '').trim();
        });
        return row;
      })
      .filter((r) => r[idKey]);
  });
  return out;
}
