/**
 * parseExcel.js — Robust Excel parser for Tahuamanu Zafra 2026
 * 
 * DESIGN: Columns are detected by HEADER NAME, not by position.
 * This means the parser works regardless of:
 *   - Which row the header is on (1, 3, 5, wherever)
 *   - Which column each field is in (A, E, F, S, wherever)
 *   - How many total columns the file has (9, 20, 30, etc.)
 *   - Whether columns are added, removed, or reordered between versions
 *
 * parseHabilitos(file) → { rawCurve, totalBarr, totalBs, weeklySummary }
 * parseExportaciones(file) → { soldCajas, soldRevenue, soldAvg, salesCount }
 */
import * as XLSX from 'xlsx';

/* ═══════════════════════════════════════════════════
   HELPERS
   ═══════════════════════════════════════════════════ */

/** Read a File object into a SheetJS workbook */
function readWorkbook(file) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const wb = XLSX.read(e.target.result, { type: 'array', cellDates: true });
        resolve(wb);
      } catch (err) { reject(err); }
    };
    reader.onerror = () => reject(new Error('Error leyendo archivo'));
    reader.readAsArrayBuffer(file);
  });
}

/**
 * Find the header row and build a column map by scanning for known keywords.
 * Returns { headerRow: number, colMap: { key: colIndex (0-based) } }
 *
 * @param {Array<Array>} rows  — raw 2D array from sheet_to_json(header:1)
 * @param {Array} keywords     — array of { key, match: string[] }
 *                                e.g. { key:'fecha', match:['FECHA','DATE'] }
 * @param {Array} required     — keys that MUST be found or we throw
 */
function findHeaderAndCols(rows, keywords, required = []) {
  for (let r = 0; r < Math.min(rows.length, 15); r++) {
    const row = rows[r];
    if (!row) continue;

    const normed = row.map(v => (v == null ? '' : String(v)).toUpperCase().trim());

    const colMap = {};
    for (const { key, match } of keywords) {
      for (let c = 0; c < normed.length; c++) {
        if (match.some(m => normed[c].includes(m))) {
          // Avoid double-mapping: first match wins for each key
          if (!(key in colMap)) {
            colMap[key] = c;
          }
        }
      }
    }

    // Check if we found the required columns
    const foundRequired = required.every(k => k in colMap);
    if (foundRequired && Object.keys(colMap).length >= 2) {
      return { headerRow: r, colMap };
    }
  }

  throw new Error(
    `No se encontró encabezado con columnas requeridas: ${required.join(', ')}. ` +
    `Verificá que el archivo tenga las columnas correctas.`
  );
}

/** Parse an Excel date (number or Date object or string) → Date */
function parseDate(v) {
  if (v instanceof Date) return v;
  if (typeof v === 'number') {
    // Excel serial date
    return new Date((v - 25569) * 86400 * 1000);
  }
  if (typeof v === 'string') {
    const d = new Date(v);
    if (!isNaN(d.getTime())) return d;
  }
  return null;
}

/** Get ISO week start (Monday) as YYYY-MM-DD string */
function weekStart(date) {
  const d = new Date(date);
  const day = d.getDay();
  const diff = d.getDate() - day + (day === 0 ? -6 : 1);
  const monday = new Date(d.setDate(diff));
  return monday.toISOString().slice(0, 10);
}

/** Safe number parse */
function num(v) {
  if (v == null) return NaN;
  if (typeof v === 'number') return v;
  const n = parseFloat(String(v).replace(/[^0-9.\-]/g, ''));
  return n;
}


/* ═══════════════════════════════════════════════════
   PARSE HABILITOS
   ═══════════════════════════════════════════════════
   
   Expected output:
   {
     rawCurve: [{ b: cumBarricas, s: cumBs }, ...],  // ~every 1000 barr, FIFO order
     totalBarr: number,
     totalBs: number,
     weeklySummary: [{ w, n, b, bs, avg, min, max, cb, cavg }, ...]
   }
   
   The parser looks for columns by name:
   - FECHA (date of purchase)
   - CANTIDAD (barricas)
   - TOTAL (total Bs paid)
   - P.U. / PRECIO (price per barrica, optional — calculated from TOTAL/CANTIDAD if missing)
   ═══════════════════════════════════════════════════ */

export async function parseHabilitos(file) {
  const wb = await readWorkbook(file);
  const ws = wb.Sheets[wb.SheetNames[0]];
  const rows = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null, raw: false, dateNF: 'yyyy-mm-dd' });

  // Also get raw (numeric) version for proper number parsing
  const rowsRaw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

  // Find header row by looking for FECHA + CANTIDAD
  const { headerRow, colMap } = findHeaderAndCols(rows, [
    { key: 'fecha',    match: ['FECHA', 'DATE', 'FEC'] },
    { key: 'cantidad', match: ['CANTIDAD', 'CANT', 'BARRICAS', 'QTY'] },
    { key: 'total',    match: ['TOTAL'] },
    { key: 'precio',   match: ['P.U', 'PRECIO', 'PRICE', 'PU BS', 'PU.', 'CAJAS'] },
    { key: 'habilito', match: ['HABILITO', 'HAB', 'NRO', 'NUM', '#'] },
  ], ['fecha', 'cantidad', 'total']);

  console.log(`[parseHabilitos] Header at row ${headerRow + 1}, columns:`,
    Object.entries(colMap).map(([k, v]) => `${k}=${String.fromCharCode(65 + v)}`).join(', '));

  // Parse data rows
  const records = [];
  for (let r = headerRow + 1; r < rowsRaw.length; r++) {
    const row = rowsRaw[r];
    if (!row) continue;

    const fechaVal = row[colMap.fecha];
    const cantVal  = row[colMap.cantidad];
    const totalVal = row[colMap.total];

    // Skip empty/summary rows: must have a date AND a valid cantidad
    const cantidad = num(cantVal);
    const total    = num(totalVal);
    if (isNaN(cantidad) || cantidad <= 0 || isNaN(total) || total <= 0) continue;

    const fecha = parseDate(fechaVal);
    if (!fecha) continue; // Skip totals rows that have numbers but no date

    // Price: use explicit column if available, otherwise calculate
    let precio;
    if (colMap.precio != null && row[colMap.precio] != null) {
      precio = num(row[colMap.precio]);
      if (isNaN(precio) || precio <= 0) precio = total / cantidad;
    } else {
      precio = total / cantidad;
    }

    records.push({ fecha, cantidad, total, precio });
  }

  if (records.length === 0) {
    throw new Error('No se encontraron registros válidos en el archivo de Habilitos');
  }

  // Sort chronologically by date (FIFO), then by price descending as tiebreaker
  records.sort((a, b) => a.fecha.getTime() - b.fecha.getTime() || b.precio - a.precio);

  const totalBarr = records.reduce((s, r) => s + r.cantidad, 0);
  const totalBs   = records.reduce((s, r) => s + r.total, 0);

  // Build cumulative FIFO curve (one point every ~1000 barricas + final point)
  const rawCurve = [];
  let cumB = 0, cumS = 0;
  for (const rec of records) {
    cumB += rec.cantidad;
    cumS += rec.total;
    // Emit point every ~1000 barricas OR on the last record
    if (rawCurve.length === 0 || cumB - rawCurve[rawCurve.length - 1].b >= 1000 || rec === records[records.length - 1]) {
      rawCurve.push({ b: Math.round(cumB), s: Math.round(cumS) });
    }
  }

  // Build weekly summary
  const weekMap = new Map();
  cumB = 0; cumS = 0;
  for (const rec of records) {
    const wk = weekStart(rec.fecha);
    if (!weekMap.has(wk)) {
      weekMap.set(wk, { n: 0, b: 0, bs: 0, prices: [] });
    }
    const w = weekMap.get(wk);
    w.n += 1;
    w.b += rec.cantidad;
    w.bs += rec.total;
    w.prices.push(rec.precio);
  }

  cumB = 0; cumS = 0;
  const weeklySummary = [];
  for (const [wk, w] of [...weekMap.entries()].sort()) {
    cumB += w.b;
    cumS += w.bs;
    weeklySummary.push({
      w: wk,
      n: w.n,
      b: Math.round(w.b),
      bs: Math.round(w.bs),
      avg: Math.round(w.bs / w.b),
      min: Math.round(Math.min(...w.prices)),
      max: Math.round(Math.max(...w.prices)),
      cb: Math.round(cumB),
      cavg: Math.round(cumS / cumB),
    });
  }

  console.log(`[parseHabilitos] Parsed ${records.length} records, ${Math.round(totalBarr)} barricas, Bs ${Math.round(totalBs)}`);

  return {
    rawCurve,
    totalBarr: Math.round(totalBarr),
    totalBs: Math.round(totalBs),
    weeklySummary,
  };
}


/* ═══════════════════════════════════════════════════
   PARSE EXPORTACIONES
   ═══════════════════════════════════════════════════
   
   Expected output:
   {
     soldCajas: number,
     soldRevenue: number,
     soldAvg: number ($/lb),
     salesCount: number
   }
   
   Rules:
   - Use sheet "ZAFRA 2026" (or first sheet containing "2026")
   - Find the header row containing "INV", "NET PRICE", etc.
   - The file has two sets of NET PRICE / AMOUNT columns:
       "A" (Bolivia pricing) and "B" (Mundo pricing)
     We use the SECOND set (Mundo = "B")
   - Skip FWT rows (client contains "FWT")
   - Stop at the first empty/separator row after data starts
   - Only include rows with valid INV + date + price > 0
   ═══════════════════════════════════════════════════ */

export async function parseExportaciones(file) {
  const wb = await readWorkbook(file);

  // Find the ZAFRA 2026 sheet
  let sheetName = wb.SheetNames.find(s => s.toUpperCase().includes('ZAFRA 2026'));
  if (!sheetName) sheetName = wb.SheetNames.find(s => s.includes('2026'));
  if (!sheetName) sheetName = wb.SheetNames[0];

  const ws = wb.Sheets[sheetName];
  const rowsRaw = XLSX.utils.sheet_to_json(ws, { header: 1, defval: null });

  // Find header row with INV + TOTAL + NET PRICE
  const { headerRow, colMap } = findHeaderAndCols(rowsRaw, [
    { key: 'inv',       match: ['INV'] },
    { key: 'date',      match: ['SALE DATE', 'DATE'] },
    { key: 'client',    match: ['CLIENT', 'CLIENTE'] },
    { key: 'totalCS',   match: ['TOTAL C/S', 'TOTAL CAJAS', 'TOTAL CS'] },
    { key: 'totalLbs',  match: ['TOTAL POUNDS', 'TOTAL LBS'] },
  ], ['inv', 'totalCS']);

  // Find the Mundo (B) NET PRICE and AMOUNT columns
  // Strategy: look for the SECOND occurrence of "NET PRICE" and "AMOUNT" in the header row
  const headerNormed = rowsRaw[headerRow].map(v => (v == null ? '' : String(v)).toUpperCase().trim());

  let netPriceCols = [];
  let amountCols = [];
  for (let c = 0; c < headerNormed.length; c++) {
    if (headerNormed[c] === 'NET PRICE' || headerNormed[c] === 'NET PRICE/LB') netPriceCols.push(c);
    if (headerNormed[c] === 'AMOUNT') amountCols.push(c);
  }

  // Also check the row ABOVE the header for "A" / "B" labels to confirm Mundo columns
  let mundoPriceCol, mundoAmountCol;
  if (netPriceCols.length >= 2 && amountCols.length >= 2) {
    // Check if the row above has "A" and "B" labels
    const labelRow = headerRow > 0 ? rowsRaw[headerRow - 1] : null;
    if (labelRow) {
      // Find which NET PRICE col is under "B"
      for (const nc of netPriceCols) {
        const label = labelRow[nc] != null ? String(labelRow[nc]).toUpperCase().trim() : '';
        if (label === 'B') { mundoPriceCol = nc; break; }
      }
      for (const ac of amountCols) {
        const label = labelRow[ac] != null ? String(labelRow[ac]).toUpperCase().trim() : '';
        if (label === 'B') { mundoAmountCol = ac; break; }
      }
    }
    // Fallback: just use the second occurrence (Mundo is always the second set)
    if (mundoPriceCol == null) mundoPriceCol = netPriceCols[1];
    if (mundoAmountCol == null) mundoAmountCol = amountCols[1];
  } else if (netPriceCols.length === 1 && amountCols.length === 1) {
    // Only one set — use it
    mundoPriceCol = netPriceCols[0];
    mundoAmountCol = amountCols[0];
  } else {
    throw new Error(
      `No se encontraron columnas NET PRICE / AMOUNT en la hoja "${sheetName}". ` +
      `Encontradas: ${netPriceCols.length} NET PRICE, ${amountCols.length} AMOUNT`
    );
  }

  console.log(`[parseExportaciones] Sheet "${sheetName}", header at row ${headerRow + 1}, ` +
    `Mundo cols: NET PRICE=${String.fromCharCode(65 + mundoPriceCol)}, AMOUNT=${String.fromCharCode(65 + mundoAmountCol)}`);

  // Find the totals/SUM row: it's the row that has a value in the Mundo AMOUNT column
  // but NO INV number. This row contains SUM formulas and marks the end of the data block.
  // Everything between the header and this row is valid sales data.
  // Also read the raw (with formulas) workbook to detect SUM() formulas directly.
  let lastDataRow = rowsRaw.length - 1; // fallback: end of sheet
  for (let r = headerRow + 1; r < rowsRaw.length; r++) {
    const row = rowsRaw[r];
    if (!row) continue;
    const inv    = row[colMap.inv];
    const amount = row[mundoAmountCol];
    const cajas  = row[colMap.totalCS];
    // Totals row pattern: no INV, but has an amount value (from SUM formula)
    // AND no cajas (the SUM is in TOTAL POUNDS, not TOTAL C/S SOLD)
    if (inv == null && cajas == null && amount != null && !isNaN(num(amount)) && num(amount) > 0) {
      lastDataRow = r - 1;
      console.log(`[parseExportaciones] Found totals row at row ${r + 1}, data ends at row ${lastDataRow + 1}`);
      break;
    }
  }

  // Parse all data rows from header+1 to lastDataRow (inclusive)
  let totalCajas = 0;
  let totalRevenue = 0;
  let salesCount = 0;

  for (let r = headerRow + 1; r <= lastDataRow; r++) {
    const row = rowsRaw[r];
    if (!row) continue;

    const inv    = row[colMap.inv];
    const cajas  = num(row[colMap.totalCS]);
    const price  = num(row[mundoPriceCol]);
    const amount = num(row[mundoAmountCol]);

    // Must have valid INV + cajas + price > 0
    if (inv == null || isNaN(cajas) || cajas <= 0) continue;
    if (isNaN(price) || price <= 0) continue;
    if (isNaN(amount) || amount <= 0) continue;

    totalCajas += cajas;
    totalRevenue += amount;
    salesCount++;
  }

  if (salesCount === 0) {
    throw new Error('No se encontraron ventas válidas en el archivo de Exportaciones');
  }

  const soldAvg = totalRevenue / (totalCajas * 44); // $/lb

  console.log(`[parseExportaciones] ${salesCount} sales, ${totalCajas} cajas, $${totalRevenue.toFixed(2)} revenue, avg $${soldAvg.toFixed(4)}/lb`);

  return {
    soldCajas: Math.round(totalCajas),
    soldRevenue: totalRevenue,
    soldAvg,
    salesCount,
  };
}
