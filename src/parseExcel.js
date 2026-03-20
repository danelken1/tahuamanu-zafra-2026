import * as XLSX from 'xlsx';

function parseDate(val) {
  if (!val) return null;
  if (val instanceof Date) return val;
  if (typeof val === 'number') {
    const epoch = new Date(1899, 11, 30);
    return new Date(epoch.getTime() + val * 86400000);
  }
  const d = new Date(val);
  return isNaN(d.getTime()) ? null : d;
}

export async function parseHabilitos(file) {
  const ab = await file.arrayBuffer();
  const wb = XLSX.read(ab, { type: 'array' });
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1 });

  let headerIdx = 0;
  for (let i = 0; i < Math.min(5, rows.length); i++) {
    if ((rows[i] || []).some(c => String(c).toUpperCase().includes("CANTIDAD"))) { headerIdx = i; break; }
  }

  const purchases = [];
  for (let i = headerIdx + 1; i < rows.length; i++) {
    const row = rows[i] || [];
    const f = parseDate(row[5]), g = parseFloat(row[6]), j = parseFloat(row[9]);
    if (g > 0 && j > 0 && !isNaN(g) && !isNaN(j)) {
      purchases.push({ date: f, barr: g, bs: j, unitPrice: j / g,
        nombre: String(row[4] || '').replace(/\x00/g, '').trim(),
        tipo: String(row[7] || '').replace(/\x00/g, '').trim(),
      });
    }
  }

  // FIFO: sort chronologically
  purchases.sort((a, b) => {
    if (a.date && b.date) return a.date.getTime() - b.date.getTime();
    if (a.date) return -1; if (b.date) return 1; return 0;
  });

  let cumB = 0, cumBs = 0;
  const allPts = [];
  for (const p of purchases) { cumB += p.barr; cumBs += p.bs; allPts.push([cumB, cumBs]); }

  const curve = []; let pidx = 0;
  const targets = []; for (let t = 1000; t < cumB; t += 1000) targets.push(t); targets.push(Math.round(cumB));
  const seen = new Set();
  for (const target of targets) {
    while (pidx < allPts.length - 1 && allPts[pidx][0] < target) pidx++;
    const b = Math.round(allPts[pidx][0]), s = Math.round(allPts[pidx][1]);
    if (!seen.has(b)) { seen.add(b); curve.push({ b, s }); }
  }

  // Weekly summary
  const weeklyMap = new Map();
  for (const p of purchases) {
    if (!p.date) continue;
    const day = p.date.getDay();
    const monday = new Date(p.date); monday.setDate(p.date.getDate() - ((day + 6) % 7));
    const wk = monday.toISOString().slice(0, 10);
    if (!weeklyMap.has(wk)) weeklyMap.set(wk, { w: wk, b: 0, bs: 0, n: 0, min: Infinity, max: 0 });
    const w = weeklyMap.get(wk);
    w.b += p.barr; w.bs += p.bs; w.n += 1;
    w.min = Math.min(w.min, p.unitPrice); w.max = Math.max(w.max, p.unitPrice);
  }
  const weekly = [...weeklyMap.values()].sort((a, b) => a.w.localeCompare(b.w));
  let cb = 0, cbs = 0;
  for (const w of weekly) {
    cb += w.b; cbs += w.bs;
    w.cb = Math.round(cb); w.cavg = Math.round(cbs / cb);
    w.avg = Math.round(w.bs / w.b); w.b = Math.round(w.b); w.bs = Math.round(w.bs);
    w.min = Math.round(w.min); w.max = Math.round(w.max);
  }

  return { rawCurve: curve, totalBarr: Math.round(cumB), totalBs: Math.round(cumBs), weeklySummary: weekly };
}

export async function parseExportaciones(file) {
  const ab = await file.arrayBuffer();
  const wb = XLSX.read(ab, { type: 'array' });
  let ws = null;
  for (const name of wb.SheetNames) { if (name.toUpperCase().includes("ZAFRA")) { ws = wb.Sheets[name]; break; } }
  if (!ws) ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1 });

  let headerIdx = 0;
  for (let i = 0; i < Math.min(10, rows.length); i++) {
    if ((rows[i] || []).some(c => String(c).toUpperCase().includes("TOTAL C/S"))) { headerIdx = i; break; }
  }

  // Contiguous block: skip empty rows after header, then stop at first non-valid INV
  let totalCajas = 0, totalLbs = 0, totalAmount = 0, salesCount = 0;
  let foundData = false;
  for (let i = headerIdx + 1; i < rows.length; i++) {
    const row = rows[i] || [];
    const a = row[0]; // INV

    // Skip empty/blank rows before data starts
    if (!foundData) {
      if (a == null || a === '' || String(a).trim() === '') continue;
      const aNum = typeof a === 'number' ? a : parseFloat(a);
      if (isNaN(aNum) || aNum <= 0) continue;
      foundData = true;
    }

    // Once data started, stop at first row without valid INV
    if (foundData) {
      if (a == null || a === '' || String(a).trim() === '') break;
      const aNum = typeof a === 'number' ? a : parseFloat(a);
      if (isNaN(aNum) || aNum <= 0) break;
    }

    const v = parseFloat(row[21]), z = parseFloat(row[25]), aa = parseFloat(row[26]);
    if (v > 0 && z > 0 && !isNaN(v) && !isNaN(z)) {
      totalCajas += v;
      totalLbs += v * 44;
      totalAmount += (!isNaN(aa) && aa > 0) ? aa : v * 44 * z;
      salesCount++;
    }
  }

console.log('EXPORT PARSE:', { totalCajas, totalLbs, totalAmount, salesCount, headerIdx, foundData });

  return {
    soldCajas: Math.round(totalCajas),
    soldLbs: Math.round(totalLbs),
    soldRevenue: Math.round(totalAmount * 100) / 100,
    soldAvg: totalAmount / totalLbs,
    salesCount,
  };
}
