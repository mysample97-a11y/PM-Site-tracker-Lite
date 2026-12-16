/**
 * Extra columns from the Sites register that the shared parser does not capture.
 *
 * The register's "Resource (R code)" column (for example "R5,R3,R4") says who is
 * working on each site. The shared parser only knows a "Coordinator" column, so
 * the resources would be lost. Read here, so the parser stays identical to the
 * full tracker's.
 */

const norm = (s) => String(s ?? '').toLowerCase().replace(/[^a-z0-9]/g, '');
const txt = (v) => (v == null ? '' : String(v).trim());

/** "R5,R3, R4 / R1" gives ["R5", "R3", "R4", "R1"]. */
export function splitResources(value) {
  const seen = new Set();
  const out = [];
  for (const part of txt(value).split(/[,;/&\n]+|\s{2,}/)) {
    const r = part.trim();
    if (r && r !== '-' && !seen.has(r.toUpperCase())) { seen.add(r.toUpperCase()); out.push(r); }
  }
  return out;
}

/**
 * Puts site.resources (an array of codes) on every site, read from the raw
 * workbook. Safe to run twice; sites with no entry get an empty array.
 */
export function attachRegister(model, wb) {
  let hit = null;
  for (const sh of wb.sheets || []) {
    const rows = sh.rows || [];
    for (let r = 0; r < Math.min(rows.length, 40); r++) {
      const cells = (rows[r] || []).map(norm);
      const code = cells.indexOf('sitecode');
      if (code >= 0) { hit = { rows, r, cells, code }; break; }
    }
    if (hit) break;
  }
  const byCode = new Map();
  if (hit) {
    const res = hit.cells.findIndex((c) => /^resource/.test(c) || c === 'rcode' || c === 'resources');
    if (res >= 0) {
      for (let r = hit.r + 1; r < hit.rows.length; r++) {
        const row = hit.rows[r] || [];
        const code = txt(row[hit.code]);
        if (code) byCode.set(code, splitResources(row[res]));
      }
    }
  }
  for (const site of model.sites || []) site.resources = byCode.get(site.code) || [];
  return model;
}
