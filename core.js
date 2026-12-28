/* Generador de diapositivas Salva Energy — lectura del Excel y armado del PowerPoint.
   Usa los globales XLSX (SheetJS) y PptxGenJS. ASSETS viene de assets.js. */

const SHEETS = ['Datos2', 'Área', 'Cálculos', 'Liquidación', 'SIGO', 'Capital propio', 'A O&M', 'Producción', 'Resumen', 'Capex completo', 'Prestamo 5 años', 'Análisis cliente financiamiento'];
const norm = s => String(s).normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/\s+/g, ' ').trim();

function sheetNamesToRead(allNames) {
  const out = [];
  for (const want of SHEETS) {
    const hit = allNames.find(n => norm(n) === norm(want));
    if (hit) out.push(hit);
  }
  return out;
}

function makeReader(wb) {
  const map = {};
  for (const n of wb.SheetNames) map[norm(n)] = wb.Sheets[n];
  const missing = new Set();
  const sh = name => { const s = map[norm(name)]; if (!s) missing.add(name); return s; };
  // celdas con error de Excel (#¡VALOR!, #N/A, #DIV/0!…) se tratan como vacías: su código interno no es un dato
  const v = (name, addr) => { const s = sh(name); const c = s && s[addr]; return c && c.t !== 'e' ? c.v : null; };
  const num = (name, addr) => { const x = v(name, addr); return typeof x === 'number' && isFinite(x) ? x : (x != null && !isNaN(parseFloat(x)) ? parseFloat(x) : null); };
  const row = (name, r, c1, c2) => { const out = []; for (let c = XLSX.utils.decode_col(c1); c <= XLSX.utils.decode_col(c2); c++) out.push(v(name, XLSX.utils.encode_col(c) + r)); return out; };
  const col = (name, c, r1, r2) => { const out = []; for (let r = r1; r <= r2; r++) out.push(v(name, c + r)); return out; };
  const cells = name => { const s = sh(name); if (!s) return []; return Object.keys(s).filter(k => k[0] !== '!' && s[k].t !== 'e').map(k => { const d = XLSX.utils.decode_cell(k); return { r: d.r, c: d.c, v: s[k].v }; }); };
  const at = (name, r, c) => v(name, XLSX.utils.encode_cell({ r, c }));
  const atn = (name, r, c) => { const x = at(name, r, c); return typeof x === 'number' && isFinite(x) ? x : null; };
  return { v, num, row, col, cells, at, atn, missing };
}

const MES = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Sep', 'Oct', 'Nov', 'Dic'];
function mesLabel(x) {
  let d = null;
  if (x instanceof Date) d = x;
  else if (typeof x === 'number' && x > 20000) { const p = XLSX.SSF.parse_date_code(x); d = new Date(Date.UTC(p.y, p.m - 1, p.d)); }
  if (!d) return x == null ? '' : String(x);
  return MES[d.getUTCMonth()] + '-' + String(d.getUTCFullYear()).slice(2);
}
const n0 = x => (typeof x === 'number' && isFinite(x) ? x : 0);

/* Extrae todos los valores de cada diapositiva. */
function extract(wb) {
  const R = makeReader(wb);
  const D = {};
  // Diapositiva 3 — Datos2
  // Filas ubicadas por su etiqueta («Consumo actual», «Costo energía …») y la fila de meses más cercana arriba.
  const d2 = R.cells('Datos2'); const d2t = x => typeof x.v === 'string' ? norm(x.v) : '';
  const lConsumo = d2.filter(x => /^consumo actual/.test(d2t(x))).sort((a, b) => a.r - b.r)[0];
  const lCosto = d2.filter(x => /^costo (de la )?energ/.test(d2t(x))).sort((a, b) => a.r - b.r)[0];
  let mesesRaw = R.row('Datos2', 5, 'N', 'Z'), cols = null;
  if (lConsumo) {
    for (let r = lConsumo.r - 1; r >= Math.max(0, lConsumo.r - 6) && !cols; r--) {
      const ds = d2.filter(x => x.r === r && x.c > lConsumo.c && ((typeof x.v === 'number' && x.v > 30000 && x.v < 80000) || x.v instanceof Date)).sort((a, b) => a.c - b.c);
      if (ds.length >= 6) { cols = ds.slice(0, 13).map(x => x.c); mesesRaw = ds.slice(0, 13).map(x => x.v); }
    }
  }
  const rowVals = (lab, fallbackRow) => cols && lab ? cols.map(c => n0(R.atn('Datos2', lab.r, c))) : R.row('Datos2', fallbackRow, 'N', 'Z').map(n0);
  D.s3 = { meses: mesesRaw.map(mesLabel), costo: rowVals(lCosto, 7), consumo: rowVals(lConsumo, 6) };
  // Unidad del costo: «MCOP»/«millones» en la etiqueta, o valores pequeños → millones; si no, miles
  const avgC = D.s3.costo.reduce((a, b) => a + b, 0) / Math.max(1, D.s3.costo.filter(x => x).length);
  const mill = (lCosto && /mcop|millon/.test(d2t(lCosto))) || (avgC > 0 && avgC < 100);
  D.s3.unidad = mill ? 'millones' : 'miles';
  D.s3.costoAnual = Math.round(D.s3.costo.slice(0, 12).reduce((a, b) => a + b, 0) * (mill ? 1e6 : 1e3) / 1000) * 1000;
  // Diapositiva 4 — Área
  const txt = String(R.v('Área', 'B3') || '');
  const m = txt.match(/(\d+[.,]?\d*)\s*m/i);
  const req = R.num('Cálculos', 'C47');
  D.s4 = { areaReq: req != null ? Math.round(req) : null, areaDisp: m ? Math.round(parseFloat(m[1].replace(',', '.'))) : (req != null ? Math.round(req) : null), nota: txt };
  // Diapositiva 5 — Cálculos y Liquidación
  // Inversores de «Equipos principales» con cantidad > 0, una línea por cada uno
  const invs = [];
  for (let r = 9; r <= 20; r++) {
    const d = String(R.v('Capex completo', 'B' + r) || ''), q = R.num('Capex completo', 'F' + r);
    if (/inversor/i.test(d) && q > 0) {
      const kw = (d.match(/(\d+[.,]?\d*)\s*kw/i) || [])[1];
      const fase = /trif[aá]sic|3f|3 ?fases/i.test(d) ? '3F ' : /monof[aá]sic|1f/i.test(d) ? '1F ' : '';
      const tipo = /h[ií]brid/i.test(d) ? 'Híbrido' : /off ?grid/i.test(d) ? 'Off Grid' : 'On Grid';
      const marca = (d.match(/goodwe|growatt|huawei|fronius|deye|sma\b|solis|victron/i) || [''])[0].replace(/goodwe/i, 'GoodWe').replace(/growatt/i, 'Growatt').replace(/huawei/i, 'Huawei').replace(/fronius/i, 'Fronius').replace(/deye/i, 'Deye').replace(/solis/i, 'Solis').replace(/victron/i, 'Victron');
      invs.push(`${q} Inversor ${tipo} ${fase}${kw ? kw.replace('.', ',') + ' kW ' : ''}${marca}`.replace(/\s+/g, ' ').trim());
    }
  }
  const inv = invs.join(' / ');
  D.s5 = {
    np: R.num('Cálculos', 'D2'), pm: R.num('Cálculos', 'H3'), potencia: R.num('Cálculos', 'D8'),
    inversor: inv || '1 Inversor On Grid',
    produccion: R.num('Liquidación', 'D2'), consumo: R.num('Liquidación', 'D3'), cubrimiento: R.num('Liquidación', 'F2'),
    horaConsumo: R.col('Liquidación', 'D', 6, 29).map(n0), horaProd: R.col('Liquidación', 'E', 6, 29).map(n0),
    importada: R.num('Liquidación', 'F37'), importadaPct: R.num('Liquidación', 'H37'),
    excedentes: R.num('Liquidación', 'F32'), excedentesPct: R.num('Liquidación', 'H32'),
    autoconsumo: R.num('Liquidación', 'F38'), autoconsumoPct: R.num('Liquidación', 'H38'),
  };
  if (!(D.s5.cubrimiento > 0) && D.s5.consumo) D.s5.cubrimiento = D.s5.produccion / D.s5.consumo;
  D.s5.anual = (D.s5.produccion || 0) * 12;
  D.s5.co2 = D.s5.anual * 0.64 / 1000; // toneladas/año con factor 0,64 kg CO2/kWh
  // Diapositiva 6 — Resumen (factura)
  D.s6 = {
    meses: R.row('Resumen', 12, 'E', 'Q').map(mesLabel),
    actual: R.row('Resumen', 13, 'E', 'Q').map(n0),
    costoESFV: R.row('Resumen', 15, 'E', 'Q').map(n0),
    futura: R.row('Resumen', 14, 'E', 'Q').map(n0), // mismos meses que la fila 12 (E:Q); antes se leía corrida una columna
    ahorro: R.row('Resumen', 17, 'E', 'Q').map(n0),
  };
  // Diapositiva 7 y 9 — SIGO. Todo se ubica por títulos y por los datos, no por posición.
  const sg = R.cells('SIGO');
  const tx = x => typeof x.v === 'string' ? norm(x.v) : '';
  const firstOf = arr => arr.sort((a, b) => a.r - b.r || a.c - b.c)[0];
  const head = res => { for (const re of res) { const h = firstOf(sg.filter(x => re.test(tx(x)))); if (h) return h; } return null; };
  // Columnas de la tabla de precios (preferimos "PV ...", luego "Precio de venta ...", luego la tabla dinámica "Suma de ...")
  const colAntes = head([/^pv antes (de )?iva$/, /^precio de venta antes (de )?iva$/, /^(suma de )?(pv|precio de venta) antes (de )?iva$/]);
  const colIva = head([/^pv iva incluido$/, /^precio de venta iva incluido$/, /^(suma de )?(pv|precio de venta) (iva incluido|con iva)$/]);
  const labelCol = h => { const left = sg.filter(x => x.r === h.r && x.c < h.c && tx(x)); return left.length ? Math.min(...left.map(x => x.c)) : Math.max(0, h.c - 1); };
  D.s7 = { detalle: [], flujo: [], total: [0, 0] };
  if (colAntes) {
    const lc = labelCol(colAntes);
    for (let r = colAntes.r + 1; r < colAntes.r + 80; r++) {
      const l = R.at('SIGO', r, lc);
      if (l == null || l === '') { if (D.s7.detalle.length) break; else continue; }
      const a = n0(R.atn('SIGO', r, colAntes.c)), b = n0(colIva ? R.atn('SIGO', r, colIva.c) : null);
      if (/^total/.test(norm(l))) { D.s7.total = [a, b]; break; }
      D.s7.detalle.push([String(l), a, b]);
    }
    if (!D.s7.total[0]) D.s7.total = [D.s7.detalle.reduce((s, r) => s + r[1], 0), D.s7.detalle.reduce((s, r) => s + r[2], 0)];
  }
  const hFl = head([/^flujo de caja$/]);
  if (hFl) {
    const inRow = re => (sg.find(x => x.r === hFl.r && re.test(tx(x))) || {}).c;
    const cP = inRow(/^porcentaje|^%/), cVA = inRow(/antes (de )?iva|sin iva/), cVC = inRow(/con iva|iva incluido/);
    for (let r = hFl.r + 1; r < hFl.r + 20; r++) {
      const l = R.at('SIGO', r, hFl.c);
      if (l == null || l === '' || /^total/.test(norm(l))) break;
      D.s7.flujo.push([String(l).trim(), n0(R.atn('SIGO', r, cP)), n0(R.atn('SIGO', r, cVA)), n0(R.atn('SIGO', r, cVC))]);
    }
  }
  // Diapositiva 9: el bloque de 3 valores que el Excel ya calcula (IVA; antes de IVA ÷ 2; antes de IVA ÷ 5),
  // en vertical u horizontal, donde sea que esté en SIGO. Si no hay, se calcula con la tabla de precios.
  const nums = {}; sg.forEach(x => { if (typeof x.v === 'number' && isFinite(x.v)) nums[x.r + ',' + x.c] = x.v; });
  const totA = D.s7.total[0], cands = [];
  sg.forEach(x => {
    if (typeof x.v !== 'number' || !(x.v > 0)) return;
    for (const [dr, dc] of [[1, 0], [0, 1]]) {
      const v2 = nums[(x.r + dr) + ',' + (x.c + dc)], v3 = nums[(x.r + 2 * dr) + ',' + (x.c + 2 * dc)];
      if (v2 > 0 && v3 > 0 && Math.abs(v2 / v3 - 2.5) < 1e-6 && x.v < v2 * 2) {
        const base = v2 * 2;
        cands.push({ iva: x.v, base, fit: totA ? Math.abs(base - totA) / totA : 1, r: x.r });
      }
    }
  });
  cands.sort((a, b) => a.fit - b.fit || a.r - b.r);
  const blk = cands[0];
  if (blk && (blk.fit < 0.15 || !totA)) {
    D.s9 = { iva: blk.iva, renta: blk.base / 2, dep: blk.base / 5, fuente: 'bloque calculado en SIGO' };
  } else {
    D.s9 = { iva: D.s7.total[1] - D.s7.total[0], renta: D.s7.total[0] / 2, dep: D.s7.total[0] / 5, fuente: 'tabla de precios de SIGO' };
  }
  // Costo del trámite UPME: tabla «Trámites UPME» por rango de inversión (MCOP, precio de venta antes de IVA).
  // El valor de la tabla está en millones (× 1.000.000); el primer rango (10 a 40) va en $800.000.
  D.s9.upmeTabla = upmeTabla(R);
  D.s9.upmeVal = upmeCosto(D.s7.total[0], D.s9.upmeTabla.tramos);
  D.s9.upme = D.s9.upmeVal ? '$' + new Intl.NumberFormat('es-CO').format(D.s9.upmeVal) + ' iva incluido' : '';
  // Diapositiva 8 — Capital propio, A O&M, Préstamo 5 años
  const anios = R.row('Capital propio', 49, 'G', 'Z'), acum = R.row('Capital propio', 52, 'G', 'Z');
  D.s8 = { anios: [], acum: [] };
  anios.forEach((a, i) => { if (a != null && a !== '' && typeof acum[i] === 'number') { D.s8.anios.push(String(a)); D.s8.acum.push(Math.round(acum[i])); } });
  const vc = r => [n0(R.num('Capital propio', 'B' + r)), n0(R.num('Capital propio', 'D' + r))];
  D.s8.vc = { actual: vc(64), esf: vc(65), ahorro: vc(66), pct: vc(67) };
  const om = R.row('A O&M', 3, 'B', 'U').map(n0);
  const first = om.findIndex(x => x > 0);
  // primer año completo: si el primero es parcial (menos del 60 % del siguiente), se toma el siguiente
  const omFull = first >= 0 && om[first + 1] && om[first] < 0.6 * om[first + 1] ? first + 1 : first;
  // O&M con IVA incluido (× 1,19), redondeado a miles
  const r1000 = x => Math.round(x * 1.19 / 1000) * 1000;
  D.s8.omAnual = omFull >= 0 ? r1000(om[omFull]) : 0;
  D.s8.om5 = first >= 0 ? r1000(om.slice(first, first + 5).reduce((a, b) => a + b, 0)) : 0;
  D.s8.omFuente = 'A O&M';
  D.why = Object.assign(D.why || {}, { 's8.omAnual': 'A O&M · fila O&M, primer año completo × 1,19 (el Excel no trae el bloque «Costos para el cliente» en Producción)', 's8.om5': 'A O&M · fila O&M, 5 años × 1,19' });
  // Preferido: hoja Producción, bloque «Costos para el cliente»: Mantenimiento + Reposición + Operación mes a mes,
  // desde el primer mes con O&M; 12 meses = anual, 60 meses = 5 años; × 1,19 (IVA) y redondeado a miles.
  {
    const cs = R.cells('Producción');
    if (cs.length) {
      const at = {}; cs.forEach(x => { at[x.r + ',' + x.c] = x.v; });
      const n = (r, c) => { const v = at[r + ',' + c]; return typeof v === 'number' && isFinite(v) ? v : 0; };
      const lab = (re, r0, r1) => cs.filter(x => x.c === 0 && x.r > r0 && x.r < r1 && typeof x.v === 'string' && re.test(x.v.trim())).sort((a, b) => a.r - b.r)[0];
      const h = cs.filter(x => x.c === 0 && typeof x.v === 'string' && /^costos para el cliente/i.test(x.v.trim())).sort((a, b) => a.r - b.r)[0];
      if (h) {
        const tot = lab(/^total/i, h.r, h.r + 15), lim = tot ? tot.r : h.r + 12;
        const rows = [/^mantenimiento/i, /^reposici/i, /^operaci/i].map(re => lab(re, h.r, lim)).filter(Boolean).map(x => x.r);
        const meses = cs.filter(x => x.r === h.r && typeof x.v === 'number' && x.v > 30000).map(x => x.c).sort((a, b) => a - b); // columnas con fecha
        let c0 = -1; for (const c of meses) { if (rows.some(r => n(r, c) > 0)) { c0 = c; break; } }
        if (rows.length && c0 > 0) {
          // suma por fila en una ventana de k meses (solo columnas con fecha), para poder explicar el resultado
          const win = k => { const cols = meses.filter(c => c >= c0).slice(0, k); const parts = rows.map(r => cols.reduce((t, c) => t + n(r, c), 0)); return { cols, parts, total: parts.reduce((a, b) => a + b, 0) }; };
          const w1 = win(12), w5 = win(60);
          if (w1.total > 0) {
            D.s8.omAnual = r1000(w1.total); D.s8.om5 = r1000(w5.total);
            const MES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
            const mes = c => { const d = at[h.r + ',' + c]; const p = typeof d === 'number' ? XLSX.SSF.parse_date_code(d) : null; return p ? MES[p.m - 1] + '-' + String(p.y).slice(2) : XLSX.utils.encode_col(c); };
            const names = rows.map(r => String(at[r + ',0']).trim());
            const m$ = x => '$' + new Intl.NumberFormat('es-CO').format(Math.round(x));
            const why = (w, k) => `Producción · Costos para el cliente, ${mes(w.cols[0])} a ${mes(w.cols[w.cols.length - 1])} (${w.cols.length} meses${w.cols.length < k ? ', el Excel no trae más' : ''}): ` +
              names.map((nm, i) => `${nm} ${m$(w.parts[i])}`).join(' + ') + ` = ${m$(w.total)} × 1,19 = ${m$(r1000(w.total))}`;
            D.s8.omFuente = 'Producción'; D.s8.omDesde = mes(c0);
            D.why = Object.assign(D.why || {}, { 's8.omAnual': why(w1, 12), 's8.om5': why(w5, 60) });
          }
        }
      }
    }
  }
  const fl = R.row('Capital propio', 50, 'G', 'Z').map(n0);
  const fpos = fl.findIndex(x => x > 0);
  D.s8.ahorroAnual = fpos >= 0 ? fl[fpos] : 0;
  D.s8.ahorro10 = fpos >= 0 ? fl.slice(fpos, fpos + 10).reduce((a, b) => a + b, 0) : 0;
  D.s8.retorno = R.num('Capital propio', 'B61');
  // Préstamo: valores ubicados por su etiqueta (el número a la derecha de cada una)
  const pr = R.cells('Prestamo 5 años');
  const byLabel = re => { const l = pr.filter(x => typeof x.v === 'string' && re.test(norm(x.v))).sort((a, b) => a.r - b.r || a.c - b.c)[0]; if (!l) return null;
    const n = pr.filter(x => x.r === l.r && x.c > l.c && typeof x.v === 'number').sort((a, b) => a.c - b.c)[0]; return n ? n.v : null; };
  // Cuota con seguros: fila «Total» del cuadro de amortización (primer mes); si no existe, el pago mensual
  D.s8.cuota = byLabel(/^total$/) || byLabel(/cuota total con seguros/) || byLabel(/^pago mensual$/) || R.num('Prestamo 5 años', 'L7');
  const plazo = byLabel(/periodo del prestamo/) || R.num('Prestamo 5 años', 'D6'), tasa = byLabel(/tasa de interes/) || R.num('Prestamo 5 años', 'D5');
  D.s8.condiciones = `${plazo || 5} años, Tasa ${tasa != null ? +(tasa * 100).toFixed(2) : 17}% E.A.`;
  // Indicadores con financiamiento — hoja «Análisis cliente financiamiento», todo por etiquetas
  const FZ = 'Análisis cliente financiamiento', fz = R.cells(FZ);
  const ft = x => typeof x.v === 'string' ? norm(x.v) : '';
  D.fin = { vc: { actual: [0, 0], esf: [0, 0], ahorro: [0, 0], pct: [0, 0] }, anios: [], acum: [], ahorro5: 0 };
  const h5 = fz.filter(x => /^5 anos$/.test(ft(x))).sort((a, b) => a.r - b.r)[0];
  const h20 = h5 && fz.find(x => x.r === h5.r && /^20 anos$/.test(ft(x)));
  if (h5 && h20) {
    const lab = fz.filter(x => x.r === h5.r && x.c < h5.c && ft(x)).sort((a, b) => a.c - b.c)[0];
    const lc = lab ? lab.c : h5.c - 1;
    for (let r = h5.r + 1; r < h5.r + 12; r++) {
      const l = norm(R.at(FZ, r, lc) || ''); if (!l) { if (r > h5.r + 1) break; else continue; }
      const pair = [n0(R.atn(FZ, r, h5.c)), n0(R.atn(FZ, r, h20.c))];
      if (/situacion actual/.test(l)) D.fin.vc.actual = pair; else if (/costo esf/.test(l)) D.fin.vc.esf = pair;
      else if (/^% ?ahorro/.test(l)) D.fin.vc.pct = pair; else if (/^ahorro/.test(l)) D.fin.vc.ahorro = pair;
    }
  }
  D.fin.ahorro5 = D.fin.vc.ahorro[0];
  // Flujo acumulado en millones: la fila «Flujo acumulado» con valores pequeños, y la fila de años más cercana arriba
  const fa = fz.filter(x => /^flujo acumulado$/.test(ft(x))).map(l => {
    const vals = fz.filter(x => x.r === l.r && x.c > l.c && typeof x.v === 'number');
    return { l, vals, max: Math.max(0, ...vals.map(x => Math.abs(x.v))) };
  }).filter(o => o.vals.length).sort((a, b) => a.max - b.max)[0];
  if (fa) {
    let yr = null;
    for (let r = fa.l.r - 1; r >= Math.max(0, fa.l.r - 12) && !yr; r--) {
      const ys = fz.filter(x => x.r === r && typeof x.v === 'number' && x.v >= 2000 && x.v <= 2100 && Number.isInteger(x.v));
      if (ys.length >= 5) yr = ys;
    }
    const start = D.s8.anios.length ? +D.s8.anios[0] : 0;
    if (yr) yr.sort((a, b) => a.c - b.c).forEach(y => {
      const v = R.atn(FZ, fa.l.r, y.c);
      if (v != null && y.v >= start) { D.fin.anios.push(String(y.v)); D.fin.acum.push(Math.round(v)); }
    });
  }
  D.missing = [...R.missing];
  return D;
}

/* ---------------------------------------------------------------- PowerPoint */
const C = { green: '31674A', navy: '15172C', lime: 'E4EAA9', bar: 'E6FEAC', mint: 'A3D1B2', ink: '1D1D1B', grey: 'F2F2F2', white: 'FFFFFF', deep: '0D3B2C' };
const FT = 'Montserrat', FB = 'Calibri';
const fmt = x => (x == null || !isFinite(x) ? '' : new Intl.NumberFormat('es-CO', { maximumFractionDigits: 0 }).format(Math.round(x)));
const money = x => '$ ' + fmt(x);
const pct = x => (x == null || !isFinite(x) ? '' : Math.round(x * 100) + '%');
const kwh = x => fmt(x) + ' kWh-mes';

function img(slide, key, x, y, w, h) {
  const a = ASSETS[key]; if (!a) return;
  // encaja dentro de la caja respetando proporción
  const r = a.w / a.h; let W = w, H = w / r; if (H > h) { H = h; W = h * r; }
  slide.addImage({ data: a.data, x: x + (w - W) / 2, y: y + (h - H) / 2, w: W, h: H });
}
function title(slide, text, o = {}) {
  slide.addText(text, Object.assign({ x: 0.5, y: 0.35, w: 9.5, h: 0.75, fontFace: FT, fontSize: 30, bold: true, color: C.navy, charSpacing: 3, margin: 0 }, o));
}

function recorteGraf(slide, a, b) { // imagen centrada en la caja, con su proporción
  const r = a.w / a.h; let w = b.w, h = w / r; if (h > b.h) { h = b.h; w = h * r; }
  slide.addImage({ data: a.data, x: b.x + (b.w - w) / 2, y: b.y + (b.h - h) / 2, w, h });
}

function build(D, opts) {
  const gim = D.img || {};
  const pptx = opts.deck || new PptxGenJS();
  pptx.layout = 'LAYOUT_WIDE'; // 13.33 x 7.5 in
  pptx.title = 'Análisis conceptual sistema solar ' + (opts.cliente || '');
  const W = 13.333, H = 7.5;
  let s;

  // 1 · Portada logo
  s = pptx.addSlide(); s.background = { color: C.green };
  s.addShape('line', { x: 0, y: 0.75, w: W, h: 0, line: { color: C.mint, width: 0.75, dashType: 'dash' } });
  img(s, 'logo_big', W / 2 - 2.2, 1.6, 4.4, 4.2);

  // 2 · Título
  s = pptx.addSlide(); s.background = { color: C.green };
  s.addImage({ data: ASSETS.cover_bg.data, x: 0, y: 0, w: 9.3, h: H, transparency: 82 });
  s.addShape('rect', { x: 9.3, y: 0, w: W - 9.3, h: H, fill: { color: C.grey } });
  img(s, 'logo_green', 9.9, 0.15, 2.9, 0.45);
  s.addText('Sistema Solar\nFotovoltaico', { x: 0.75, y: 4.6, w: 8, h: 1.4, fontFace: FT, fontSize: 40, color: C.white, charSpacing: 8, margin: 0, valign: 'bottom', paraSpaceBefore: 0, lineSpacingMultiple: 0.85 });
  s.addText('ANALISIS CONCEPTUAL', { x: 0.95, y: 6.15, w: 5, h: 0.3, fontFace: FB, fontSize: 10, italic: true, color: C.white, margin: 0 });
  const tit = (t, y) => s.addText(t, { x: 9.3, y, w: W - 9.3, h: 1.1, fontFace: 'Rockwell', fontSize: 22, bold: true, color: C.ink, align: 'center', valign: 'middle', margin: 0 });
  tit((opts.sistema || 'SISTEMA SOLAR').toUpperCase(), 1.4);
  tit((opts.cliente || 'RESIDENCIAL').toUpperCase(), 3.4);
  tit((opts.ubicacion || '').toUpperCase(), 5.4);

  // 3 · Situación energía tradicional
  s = pptx.addSlide(); s.background = { color: C.white };
  s.addShape('rect', { x: 0, y: 6.2, w: W, h: 1.3, fill: { color: C.green } });
  title(s, 'Situación Energía tradicional', { x: 0.65, y: 0.25 });
  s.addText('Consumo supuesto de energía (Basado en cuadro de Cargas y tarifa de la zona)', { x: 0.65, y: 0.95, w: 11, h: 0.4, fontFace: FB, fontSize: 16, color: C.ink, margin: 0 });
  img(s, 'icon', 12.4, 0.3, 0.55, 0.55);
  const cf = D.s3.unidad === 'millones' ? '"$" #,##0.00' : '"$" #,##0';
  if (gim.s3) recorteGraf(s, gim.s3, { x: 0.9, y: 1.5, w: 10.8, h: 4.0 }); else s.addChart([
    { type: 'bar', data: [{ name: 'Costo energía', labels: D.s3.meses, values: D.s3.costo }], options: { barGapWidthPct: 40, chartColors: [C.bar], showValue: true, dataLabelFormatCode: cf, dataLabelFontSize: 8, dataLabelPosition: 'outEnd' } },
    { type: 'line', data: [{ name: 'Consumo actual (kWh-mes)', labels: D.s3.meses, values: D.s3.consumo }], options: { chartColors: [C.navy], lineSize: 1.5, lineDataSymbol: 'none', secondaryValAxis: true, secondaryCatAxis: true } },
  ], { x: 0.9, y: 1.5, w: 10.8, h: 4.0, showLegend: true, legendPos: 'b', legendFontSize: 9, showTitle: true, title: 'Costo de la energia en ' + D.s3.unidad + ' de pesos', titleFontSize: 11, titleColor: '595959', catAxisLabelFontSize: 9,
    valAxes: [{ valAxisLabelFormatCode: cf, valAxisLabelFontSize: 9, valGridLine: { style: 'none' } }, { valAxisLabelFormatCode: '#,##0', valAxisLabelFontSize: 9, valGridLine: { style: 'none' } }],
    catAxes: [{ catAxisLabelFontSize: 9 }, { catAxisHidden: true }] });
  s.addText('COSTO ENERGIA ULTIMO AÑO: ' + '$' + fmt(D.s3.costoAnual), { x: 0.9, y: 5.55, w: 10.8, h: 0.45, fontFace: FB, fontSize: 16, color: C.ink, align: 'center', margin: 0 });

  // 4 · Requerimientos
  s = pptx.addSlide(); s.background = { color: C.white };
  s.addShape('rect', { x: 11.2, y: 0, w: W - 11.2, h: H, fill: { color: C.green } });
  img(s, 'logo_light', 11.4, 0.5, 1.75, 0.4);
  s.addShape('roundRect', { x: 0, y: 0.35, w: 5.6, h: 0.95, fill: { color: C.lime }, rectRadius: 0.12 });
  s.addText('REQUERIMIENTOS', { x: 0, y: 0.35, w: 5.6, h: 0.95, fontFace: FT, fontSize: 26, bold: true, color: C.deep, charSpacing: 5, align: 'center', valign: 'middle', margin: 0 });
  s.addText([
    { text: `Área disponible: ${fmt(D.s4.areaDisp)}m2`, options: { bullet: true, color: '1F3864' } },
    { text: `Área requerida: ${fmt(D.s4.areaReq)}m2`, options: { bullet: true, color: C.ink } },
  ], { x: 0.4, y: 1.75, w: 7, h: 0.9, fontFace: FB, fontSize: 18, margin: 0, paraSpaceAfter: 2 });
  const box = { x: 0.6, y: 2.95, w: 9.6, h: 4.1 };
  const fotos = opts.fotos || (opts.foto ? [opts.foto] : []);
  if (fotos.length) {
    // las fotos se reparten en una cuadrícula dentro del recuadro, cada una con su proporción
    const n = fotos.length, cols = n === 1 ? 1 : n <= 4 ? 2 : 3, rows = Math.ceil(n / cols), g = 0.12;
    const cw = (box.w - g * (cols - 1)) / cols, ch = (box.h - g * (rows - 1)) / rows;
    fotos.forEach((f, i) => {
      const r = f.w / f.h, c = i % cols, rw = Math.floor(i / cols);
      const inRow = rw === rows - 1 ? n - cols * (rows - 1) : cols, off = (cols - inRow) * (cw + g) / 2; // centra la última fila
      let fw = cw, fh = fw / r; if (fh > ch) { fh = ch; fw = fh * r; }
      s.addImage({ data: f.data, x: box.x + off + c * (cw + g) + (cw - fw) / 2, y: box.y + rw * (ch + g) + (ch - fh) / 2, w: fw, h: fh });
    });
  } else {
    s.addShape('rect', { ...box, fill: { color: C.grey }, line: { color: 'BFBFBF', dashType: 'dash', width: 1 } });
    s.addText('Pega aquí la foto del área\n(clic derecho › Cambiar imagen, o Insertar › Imagen)', { ...box, fontFace: FB, fontSize: 14, color: '7F7F7F', align: 'center', valign: 'middle', ph: 'area' });
  }

  const inc = Object.assign({ tr: true, fin: true, om: true, gar: true }, opts.incluir || {});
  const tb2 = (sl, rows, x, y, w, colW, o = {}) => {
    const kb = { type: 'solid', pt: 0.75, color: C.green };
    const tr = rows.map((r, i) => i === 0 ? [{ text: r[0], options: { bold: true, fill: { color: C.green }, color: C.white, colspan: 2 } }] : [{ text: r[0], options: { border: kb } }, { text: r[1], options: { border: kb } }]);
    sl.addTable(tr, Object.assign({ x, y, w, colW, fontFace: FB, fontSize: 12, color: C.ink, rowH: 0.3, margin: [0, 0.08, 0, 0.08], valign: 'middle' }, o));
  };
  const tab = (sl, t, color = C.green, tcolor = C.lime) => {
    sl.addShape('rect', { x: 0.46, y: 0, w: 2.99, h: 2.75, fill: { color } });
    sl.addShape('wave', { x: 0.46, y: 2.5, w: 2.99, h: 0.68, fill: { color } });
    sl.addText(t, { x: 0.46, y: 0.15, w: 2.99, h: 2.6, fontFace: FB, fontSize: 26, bold: true, color: tcolor, align: 'center', valign: 'middle', margin: 0 });
  };

  // Disponibilidad en la red — capacidad del transformador (dato y foto manuales)
  if (inc.tr) {
    s = pptx.addSlide(); s.background = { color: C.white };
    s.addShape('rect', { x: 10.29, y: 0, w: W - 10.29, h: H, fill: { color: C.green } });
    img(s, 'logo_light', 10.78, 0.28, 2.22, 0.59);
    s.addShape('roundRect', { x: 0, y: 0.37, w: 5.69, h: 0.93, fill: { color: C.lime }, rectRadius: 0.12 });
    s.addText('Situación Actual', { x: 0, y: 0.37, w: 5.69, h: 0.93, fontFace: FT, fontSize: 26, bold: true, color: C.deep, charSpacing: 4, align: 'center', valign: 'middle', margin: 0 });
    s.addText([{ text: `Capacidad del TR: ${opts.trKva ? opts.trKva : '____'} kVA`, options: { bullet: true } }], { x: 0.35, y: 1.44, w: 9.8, h: 0.67, fontFace: FB, fontSize: 20, color: '1F3864', margin: 0 });
    const bx = { x: 0.6, y: 2.35, w: 9.3, h: 4.75 };
    if (opts.fotoTR) {
      const r = opts.fotoTR.w / opts.fotoTR.h; let fw = bx.w, fh = fw / r; if (fh > bx.h) { fh = bx.h; fw = fh * r; }
      s.addImage({ data: opts.fotoTR.data, x: bx.x + (bx.w - fw) / 2, y: bx.y + (bx.h - fh) / 2, w: fw, h: fh });
    } else {
      s.addShape('rect', { ...bx, fill: { color: C.grey }, line: { color: 'BFBFBF', dashType: 'dash', width: 1 } });
      s.addText('Pega aquí la captura del transformador (operador de red)\n(clic derecho › Cambiar imagen, o Insertar › Imagen)', { ...bx, fontFace: FB, fontSize: 14, color: '7F7F7F', align: 'center', valign: 'middle', ph: 'tr' });
    }
  }

  // 5 · Tamaño del sistema
  s = pptx.addSlide(); s.background = { color: C.white };
  s.addShape('rect', { x: 0, y: 0, w: 1.09, h: H, fill: { color: C.navy } });
  title(s, 'Tamaño del Sistema', { x: 1.32, y: 0.3, w: 9.4, h: 1.2, fontSize: 40, charSpacing: 8, color: C.deep });
  img(s, 'logo_green', 10.75, 0.28, 2.22, 0.59);
  img(s, 'ic_sol', 1.54, 2.47, 1.0, 1.0);
  img(s, 'ic_torre', 1.54, 4.87, 1.0, 1.0);
  const kwpTxt = (D.s5.potencia / 1000).toLocaleString('es-CO', { maximumFractionDigits: 1 });
  const L = (t, b) => ({ text: t, options: { bold: !!b, breakLine: true } });
  s.addText([
    L(`${fmt(D.s5.np)} Paneles ${fmt(D.s5.pm)} W,`),
    ...String(D.s5.inversor || '').split(/\s*\/\s*/).filter(Boolean).map(t => L(t)),
    L(`${kwpTxt} kWp`),
    L('Promedio producción:'), L(`${fmt(D.s5.produccion)} kWh-mes`),
    L(`Excedentes:  ${fmt(D.s5.excedentes)} kWh-mes`),
    L(`Autoconsumo: ${fmt(D.s5.autoconsumo)} kWh-mes`),
  ], { x: 2.75, y: 2.15, w: 4.1, h: 2.7, fontFace: FB, fontSize: 14, color: C.ink, margin: 0, valign: 'top', paraSpaceAfter: 3 });
  s.addText([L('Promedio consumo red :'), L(`${fmt(D.s5.consumo)} kWh-mes`), L('Importación futura:'), { text: `${fmt(D.s5.importada)} kWh-mes` }],
    { x: 2.75, y: 5.05, w: 4.1, h: 1.9, fontFace: FB, fontSize: 14, color: C.ink, margin: 0, valign: 'top', paraSpaceAfter: 3 });
  const hrs = Array.from({ length: 24 }, (_, i) => String(i + 1));
  if (!gim.s5) s.addShape('rect', { x: 6.89, y: 2.15, w: 6.07, h: 3.07, fill: { color: 'E7E7E7' } });
  if (gim.s5) recorteGraf(s, gim.s5, { x: 6.89, y: 2.15, w: 6.07, h: 3.07 }); else s.addChart('area', [
    { name: 'Consumo horario', labels: hrs, values: D.s5.horaConsumo },
    { name: 'Producción Horaria', labels: hrs, values: D.s5.horaProd },
  ], { x: 6.89, y: 2.15, w: 6.07, h: 3.07, chartColors: [C.navy, C.bar], chartColorsOpacity: 90, showTitle: true, title: 'Funcionamiento Sistema Solar', titleFontSize: 13, titleColor: '262626', titleBold: true, showLegend: true, legendPos: 'b', legendFontSize: 8, valAxisLabelFontSize: 8, catAxisLabelFontSize: 8, valAxisLabelFormatCode: '#,##0', valGridLine: { style: 'none' }, plotArea: { fill: { color: 'E7E7E7' } } });
  const call = (t, x, y, w, col = '262626') => gim.s5 || s.addText(t, { x, y, w, h: 0.55, fontFace: FB, fontSize: 9, color: col, margin: 0 });
  call(`Energia Importada\n${fmt(D.s5.importada)} kWh-mes\n(${pct(D.s5.importadaPct)})`, 7.6, 2.55, 1.5);
  call(`Excedentes\n${fmt(D.s5.excedentes)}  kWh-mes\n(${pct(D.s5.excedentesPct)})`, 10.3, 2.45, 1.4);
  call(`Autoconsumo\n${fmt(D.s5.autoconsumo)} kWh-mes\n(${pct(D.s5.autoconsumoPct)})`, 11.35, 3.25, 1.5);
  s.addText('Nota: Para el cálculo de excedentes se asume una curva de carga donde los mayores consumos se dan en el día. Los valores reales de exportación /importación y autoconsumo dependerán del perfil de consumo del edificio.', { x: 6.89, y: 5.45, w: 6.07, h: 0.75, fontFace: FB, fontSize: 9.5, color: C.ink, margin: 0 });
  s.addText([
    { text: 'Producción anual estimada: ' }, { text: `${fmt(D.s5.anual)} kWh-año`, options: { bold: true, breakLine: true } },
    { text: 'Cubrimiento del consumo: ' }, { text: pct(D.s5.cubrimiento), options: { bold: true, breakLine: true } },
    { text: 'Reducción CO2: ' }, { text: `${fmt(D.s5.co2)} Ton/año`, options: { bold: true } },
  ], { x: 6.89, y: 6.28, w: 6.1, h: 1.05, fontFace: FB, fontSize: 14, color: '000000', margin: 0, valign: 'top' });

  // 6 · Factura de energía
  s = pptx.addSlide(); s.background = { color: C.white };
  s.addShape('rect', { x: 0, y: 0, w: W, h: 0.85, fill: { color: C.green } });
  img(s, 'icon', 12.55, 0.2, 0.45, 0.45);
  s.addText('Así se vería la factura de energía', { x: 0.35, y: 1.05, w: 9, h: 0.5, fontFace: FT, fontSize: 18, bold: true, color: C.deep, margin: 0 });
  if (gim.s6) recorteGraf(s, gim.s6, { x: 0.5, y: 1.7, w: 12.3, h: 4.6 }); else s.addChart([
    { type: 'bar', data: [
      { name: 'Factura Actual Aire', labels: D.s6.meses, values: D.s6.actual },
      { name: 'Costo ESFV', labels: D.s6.meses, values: D.s6.costoESFV },
      { name: 'Factura Futura Aire', labels: D.s6.meses, values: D.s6.futura },
    ], options: { barGrouping: 'clustered', barGapWidthPct: 60, chartColors: [C.green, C.bar, C.navy] } },
    { type: 'line', data: [{ name: 'Ahorro', labels: D.s6.meses, values: D.s6.ahorro }], options: { chartColors: ['F2D64B'], lineSize: 1.5, lineDataSymbol: 'none' } },
    // promedios de los meses mostrados: líneas horizontales con su valor escrito en el último punto (millones, como el eje)
    { type: 'line', data: [['Promedio Actual', D.s6.actual], ['Promedio Futuro', D.s6.futura]].map(([nm, v]) => {
      const xs = v.filter(x => typeof x === 'number' && isFinite(x)), m = xs.length ? xs.reduce((a, b) => a + b, 0) / xs.length : 0;
      return { name: nm, labels: D.s6.meses, values: D.s6.meses.map(() => m) };
    }), options: { chartColors: ['262626', '7F7F7F'], lineSize: 1.25, lineDataSymbol: 'none', labelLast: true, dataLabelFormatCode: '#,##0.000' } },
  ], { x: 1.2, y: 1.7, w: 10.9, h: 4.6, showTitle: true, title: 'Comparativo Facturación de energia', titleFontSize: 11, titleColor: '595959', showLegend: true, legendPos: 'b', legendFontSize: 8, valAxisLabelFormatCode: '0.000', valAxisLabelFontSize: 8, catAxisLabelFontSize: 8, catAxisLabelRotate: -90, valGridLine: { style: 'none' } });
  s.addText([{ text: 'Nota: ', options: { bold: true } }, { text: 'Los datos aquí presentados corresponden a una proyección de la factura de energía con y sin sistema solar fotovoltaico, la misma podrá variar dependiendo de los hábitos de consumo, y el valor de los precios de bolsa y tarifas de energía' }], { x: 1.0, y: 6.6, w: 11.8, h: 0.55, fontFace: FB, fontSize: 9.5, color: C.ink, margin: 0 });

  // 7 · Valor de la planta solar
  s = pptx.addSlide(); s.background = { color: C.white };
  s.addShape('rect', { x: 0, y: 0, w: W, h: 0.75, fill: { color: C.green } });
  s.addText('Valor de la Planta Solar', { x: 0.45, y: 0, w: 8, h: 0.75, fontFace: FT, fontSize: 24, bold: true, color: C.lime, charSpacing: 4, valign: 'middle', margin: 0 });
  img(s, 'logo_light', 10.8, 0.18, 1.9, 0.4);
  const th = (t, a = 'left') => ({ text: t, options: { bold: true, fill: { color: C.green }, color: C.white, align: a } });
  const td = (t, a = 'left', o = {}) => ({ text: t, options: Object.assign({ align: a }, o) });
  const detRows = [[th('DETALLE'), th('PV antes IVA', 'right'), th('PV Iva Incluido', 'right')]];
  D.s7.detalle.forEach(r => detRows.push([td(r[0]), td(money(r[1]), 'right'), td(money(r[2]), 'right')]));
  const tot = { bold: true, fill: { color: C.green }, color: C.white };
  detRows.push([td('Total general', 'left', tot), td(money(D.s7.total[0]), 'right', tot), td(money(D.s7.total[1]), 'right', tot)]);
  s.addTable(detRows, { x: 2.7, y: 1.35, w: 7.6, colW: [3.9, 1.85, 1.85], fontFace: FB, fontSize: 8.5, color: C.ink, rowH: 0.22, margin: [0.02, 0.06, 0.02, 0.06], border: { type: 'none' } });
  // cronograma (fijo, editable)
  const act = [['Orden de compra', [1]], ['Gestión Contractual', [1]], ['Anticipo (35%)', [1, 2]], ['Diseño', [3, 4, 5]], ['Adquisición Paneles e inversores', [3, 4]], ['Segundo Pago (25%)', [5]], ['Adquisición Inversores', [6, 7]], ['Tercer Pago (20%)', [8]], ['Instalación', [7, 8, 9]], ['Pruebas y Puesta en servicio', [10]], ['Cuarto Pago (20%)', [10]]];
  const gb = { type: 'solid', pt: 0.5, color: '000000' };
  const gRows = [[{ text: 'Semana', options: { bold: true, align: 'center', border: gb } }, ...Array.from({ length: 10 }, (_, i) => ({ text: String(i + 1), options: { bold: true, align: 'center', border: gb } }))]];
  act.forEach(([a, w]) => gRows.push([{ text: a, options: { bold: true, border: gb } }, ...Array.from({ length: 10 }, (_, i) => ({ text: '', options: { border: gb, fill: { color: w.includes(i + 1) ? C.green : C.white } } }))]));
  s.addTable(gRows, { x: 0.6, y: 4.2, w: 5.6, colW: [1.9, ...Array(10).fill(0.37)], fontFace: 'Cambria', fontSize: 6.5, rowH: 0.19, margin: [0, 0.03, 0, 0.03] });
  const fb = { type: 'solid', pt: 0.75, color: C.green };
  const fRows = [[th('Flujo de caja', 'center'), th('Porcentaje', 'center'), th('Valor antes  IVA', 'center'), th('Valor con IVA', 'center')]];
  D.s7.flujo.forEach(r => fRows.push([td(r[0], 'center'), td(pct(r[1]), 'center'), td(money(r[2]), 'center'), td(money(r[3]), 'center')]));
  const sum = i => D.s7.flujo.reduce((a, r) => a + r[i], 0);
  fRows.push([td('Total', 'center', tot), td(pct(sum(1)), 'center', tot), td(money(sum(2)), 'center', tot), td(money(sum(3)), 'center', tot)]);
  fRows.forEach(r => r.forEach(c => (c.options.border = fb)));
  s.addTable(fRows, { x: 6.85, y: 4.2, w: 6.1, colW: [2.1, 1.0, 1.5, 1.5], fontFace: FB, fontSize: 9.5, color: C.ink, rowH: 0.36, valign: 'middle' });

  // 8 · Indicadores económicos
  s = pptx.addSlide(); s.background = { color: C.white };
  s.addShape('rect', { x: 0.45, y: 0, w: 2.6, h: 2.6, fill: { color: C.green } });
  s.addShape('wave', { x: 0.45, y: 2.35, w: 2.6, h: 0.6, fill: { color: C.green } });
  s.addText('Indicadores\neconómicos\nCapital propio', { x: 0.45, y: 0.2, w: 2.6, h: 2.3, fontFace: FB, fontSize: 21, bold: true, color: C.lime, align: 'center', valign: 'middle', margin: 0 });
  const kb = { type: 'solid', pt: 0.75, color: C.green };
  const kt = (rows, y) => {
    const tr = rows.map((r, i) => i === 0 ? [{ text: r[0], options: { bold: true, fill: { color: C.green }, color: C.white, colspan: 2 } }] : [{ text: r[0], options: { border: kb } }, { text: r[1], options: { border: kb } }]);
    s.addTable(tr, { x: 6.95, y, w: 5.9, colW: [3.6, 2.3], fontFace: FB, fontSize: 10, color: C.ink, rowH: 0.26, margin: [0, 0.08, 0, 0.08], valign: 'middle' });
  };
  kt([['Costos asumidos por el cliente'], ['Costos estimados anuales de O&M', money(D.s8.omAnual).replace('$ ', '$')], ['Costos estimados  de O&M en 5 años', money(D.s8.om5).replace('$ ', '$')]], 0.15);
  kt([['Ahorros esperados con la planta solar'], ['Ahorros anuales estimados', money(D.s8.ahorroAnual)], [`Ahorros estimados en ${D.s8.ahorroAnios || 10} años`, money(D.s8.ahorro10)], ['Tiempo de retorno de la inversión', (D.s8.retorno != null ? D.s8.retorno.toFixed(1).replace('.', ',') : '') + ' años']], 1.1);
  s.addText('FLUJO ACUMULADO', { x: 9.0, y: 2.35, w: 4, h: 0.3, fontFace: FB, fontSize: 11, bold: true, color: '7F7F7F', charSpacing: 3, align: 'center', margin: 0 });
  if (gim.s8) recorteGraf(s, gim.s8, { x: 8.4, y: 2.6, w: 4.8, h: 2.75 }); else s.addChart('bar', [{ name: 'Flujo acumulado', labels: D.s8.anios, values: D.s8.acum }], { x: 8.4, y: 2.6, w: 4.8, h: 2.75, chartColors: [C.green], barGapWidthPct: 60, showValue: true, dataLabelFontSize: 6, dataLabelPosition: 'outEnd', dataLabelFormatCode: '0', valAxisLabelFontSize: 7, catAxisLabelFontSize: 7, catAxisLabelRotate: -90, valGridLine: { style: 'none' }, catAxisLabelPos: 'low' });
  const vb = (t, b, a = 'right') => ({ text: t, options: { bold: !!b, align: a, fill: b ? { color: C.lime } : undefined } });
  const vRows = [[vb('Valores Corrientes', 1, 'center'), vb((D.s8.cols || ['5 años'])[0], 1, 'center'), vb((D.s8.cols || [0, '20 años'])[1], 1, 'center')],
    [vb('Situación Actual', 0, 'center'), vb(money(D.s8.vc.actual[0])), vb(money(D.s8.vc.actual[1]))],
    [vb('Costo ESF', 0, 'center'), vb(money(D.s8.vc.esf[0])), vb(money(D.s8.vc.esf[1]))],
    [vb('Ahorro', 0, 'center'), vb(money(D.s8.vc.ahorro[0])), vb(money(D.s8.vc.ahorro[1]))],
    [vb('% ahorro', 0, 'center'), vb(pct(D.s8.vc.pct[0])), vb(pct(D.s8.vc.pct[1]))]];
  s.addTable(vRows, { x: 1.0, y: 3.35, w: 5.2, colW: [1.8, 1.7, 1.7], fontFace: FB, fontSize: 10, color: C.ink, rowH: 0.26, margin: [0, 0.08, 0, 0.08], valign: 'middle' });
  s.addText('*Ahorro sin descontar beneficios tributarios', { x: 1.0, y: 4.85, w: 5, h: 0.3, fontFace: FB, fontSize: 10, color: C.ink, margin: 0 });
  kt([['Financiamiento'], ['Cuota fija', D.s8.cuota == null ? '' : money(Math.round(D.s8.cuota / 1000) * 1000)], ['Condiciones', D.s8.condiciones]], 5.5);
  img(s, 'icon', 0.6, 6.4, 0.5, 0.5);

  // Indicadores económicos — Financiamiento
  if (inc.fin) {
    s = pptx.addSlide(); s.background = { color: C.white };
    tab(s, 'Indicadores\neconómicos\nFinanciamiento');
    tb2(s, [['Costos asumidos por el cliente'], ['Costos estimados anuales de O&M', '$ ' + fmt(D.s8.omAnual) + ' **'], ['Costos estimados  de O&M en 5 años', '$ ' + fmt(D.s8.om5)]], 4.26, 0.21, 8.57, [5.0, 3.57]);
    tb2(s, [['Ahorros esperados con la planta solar'], ['Ahorros estimados en 5 años', money(D.fin.ahorro5)]], 4.26, 1.4, 8.57, [5.0, 3.57]);
    tb2(s, [['Financiamiento'], ['Cuota', money(D.s8.cuota)], ['Condiciones', D.s8.condiciones.replace(' E.A.', '')]], 4.26, 2.3, 8.57, [5.0, 3.57]);
    const fv = (t, b, a = 'right') => ({ text: t, options: { bold: !!b, align: a, fill: b ? { color: 'DDF3D3' } : undefined, border: { type: 'solid', pt: 0.5, color: '000000' } } });
    const fr = [[fv('Descripción', 1, 'center'), fv((D.fin.cols || ['5 años'])[0], 1, 'center'), fv((D.fin.cols || [0, '20 años'])[1], 1, 'center')],
      [fv('Situación Actual', 0, 'center'), fv(money(D.fin.vc.actual[0])), fv(money(D.fin.vc.actual[1]))],
      [fv('Costo ESF', 0, 'center'), fv(money(D.fin.vc.esf[0])), fv(money(D.fin.vc.esf[1]))],
      [fv('Ahorro', 0, 'center'), fv(money(D.fin.vc.ahorro[0])), fv(money(D.fin.vc.ahorro[1]))],
      [fv('% ahorro', 0, 'center'), fv(pct(D.fin.vc.pct[0]), 0, 'center'), fv(pct(D.fin.vc.pct[1]), 0, 'center')]];
    s.addTable(fr, { x: 0.46, y: 3.68, w: 4.37, colW: [1.45, 1.46, 1.46], fontFace: FB, fontSize: 9.5, color: C.ink, rowH: 0.3, margin: [0, 0.06, 0, 0.06], valign: 'middle' });
    if (gim.fin) recorteGraf(s, gim.fin, { x: 5.03, y: 3.46, w: 7.81, h: 3.26 }); else s.addChart('bar', [{ name: 'Flujo acumulado', labels: D.fin.anios, values: D.fin.acum }], { x: 5.03, y: 3.46, w: 7.81, h: 3.26, chartColors: [C.green], barGapWidthPct: 60, showTitle: true, title: 'Flujo acumulado', titleFontSize: 13, titleColor: '7F7F7F', titleBold: true, showValue: true, dataLabelFontSize: 7, dataLabelPosition: 'outEnd', dataLabelFormatCode: '0', valAxisLabelFontSize: 8, catAxisLabelFontSize: 8, catAxisLabelRotate: -90, valGridLine: { style: 'none' }, catAxisLabelPos: 'low' });
    s.addText('*Ahorro sin descontar beneficios tributarios\n** Valores estimados de O&M para cálculo de indicadores financieros IVA incluido', { x: 0.34, y: 6.6, w: 7.5, h: 0.7, fontFace: FB, fontSize: 12, color: C.ink, margin: 0 });
    img(s, 'icon', 12.25, 6.71, 0.59, 0.62);
  }

  // 9 · Beneficios tributarios
  s = pptx.addSlide(); s.background = { color: C.white };
  s.addShape('rect', { x: 0.35, y: 0, w: 2.95, h: 2.0, fill: { color: C.navy } });
  s.addShape('wave', { x: 0.35, y: 1.8, w: 2.95, h: 0.55, fill: { color: C.navy } });
  s.addText('Beneficios\nTributarios', { x: 0.35, y: 0.2, w: 2.95, h: 1.7, fontFace: FB, fontSize: 21, bold: true, color: C.white, align: 'center', valign: 'middle', margin: 0 });
  img(s, 'icon', 12.35, 0.3, 0.5, 0.5);
  const ben = [['Exclusión del IVA', D.s9.iva, C.deep, C.white, 'D9D9D9'], ['Descontar de la declaración de renta hasta 50% de la inversión', D.s9.renta, C.green, C.white, 'C55A11'], ['Depreciación acelerada del activo', D.s9.dep, C.mint, C.white, 'C55A11']];
  ben.forEach(([t, v, bg, fg, ln], i) => {
    const y = 1.0 + i * 1.75;
    s.addShape('rect', { x: 3.5, y: y + 0.55, w: 9.15, h: 0.9, fill: { color: C.white }, line: { color: ln, width: 0.75 } });
    s.addShape('roundRect', { x: 3.9, y, w: 5.25, h: 1.05, fill: { color: bg }, rectRadius: 0.12 });
    s.addText([{ text: t, options: { breakLine: true } }, { text: `($ ${fmt(v)})`, options: { fontSize: i === 0 ? 13 : 16 } }], { x: 4.05, y, w: 5.0, h: 1.05, fontFace: FB, fontSize: 18, color: fg, valign: 'middle', margin: 0 });
  });
  s.addText('Costo trámite ante la UPME para obtener certificado tributario\n\n(' + (D.s9.upme || '') + ')', { x: 0.8, y: 4.4, w: 2.4, h: 1.7, fontFace: FB, fontSize: 12, color: C.ink, margin: 0, valign: 'top' });

  // O&M
  if (inc.om) {
    s = pptx.addSlide(); s.background = { color: C.white };
    tab(s, 'O&M');
    const P = (h, t) => [{ text: h, options: { bold: true, breakLine: true } }, { text: t, options: { breakLine: true } }];
    s.addText([
      ...P('Servicio Postventa:', 'Salva Energy cuenta con una línea de atención al cliente con matriz de escalamiento y monitoreo permanente de las plantas que se encuentran en garantía y tienen suscrito el contrato de mantenimiento con Salva Energy.'),
      ...P('Operación:', 'Salva Energy dentro de la oferta económica incluye 1 año de supervisión y operación remota de la planta, mediante la cual se coordina al equipo técnico en caso de requerir presencia en sitio.'),
      { text: 'Mantenimiento', options: { bold: true, breakLine: true } },
      { text: 'Salva Energy dentro de la oferta económica incluye 1 año de mantenimiento de la planta, mediante la cual se atienden preventivos, predictivos y correctivos, de acuerdo con las siguientes rutinas de mantenimiento:' },
    ], { x: 4.17, y: 0.2, w: 8.6, h: 3.7, fontFace: FB, fontSize: 13.5, color: '000000', margin: 0, valign: 'top', paraSpaceAfter: 6 });
    const ob = { type: 'solid', pt: 0.75, color: '000000' };
    const oh = t => ({ text: t, options: { bold: true, fill: { color: C.green }, color: C.white, align: 'center', border: ob } });
    const oc = (t, a = 'left') => ({ text: t, options: { align: a, border: ob } });
    s.addTable([[oh('Item'), oh('Rutina'), oh('Descripción'), oh('No Visitas anuales')],
      [oc('1', 'center'), oc('Lavado de Paneles Solares'), oc('El lavado de paneles solares se realiza trimestralmente, y consiste en el lavado de todos los paneles, con agua y jabón para evitar que la producción disminuya por suciedad del panel'), oc('4', 'center')],
      [oc('2', 'center'), oc('Mantenimiento Eléctrico y mecánico'), oc('El mantenimiento eléctrico consiste en la limpieza eléctrica de los tableros, e inversores, incluye limpieza de contactos y reapriete de conexiones eléctricas y mecánicas y verificación de cableado'), oc('2', 'center')],
      [oc('3', 'center'), oc('Termografía'), oc('Inspección con cámara termográfica para identificar puntos calientes y generar un plan de acción para su corrección'), oc('1', 'center')]],
      { x: 4.29, y: 4.0, w: 7.6, colW: [0.6, 1.8, 4.0, 1.2], fontFace: FB, fontSize: 10, color: C.ink, margin: [0.02, 0.05, 0.02, 0.05], valign: 'middle' });
    img(s, 'icon', 12.25, 6.71, 0.59, 0.62);
  }

  // Garantías: una tarjeta por garantía, con los años en grande
  if (inc.gar) {
    s = pptx.addSlide(); s.background = { color: C.white };
    s.addShape('rect', { x: 0, y: 0, w: W, h: 0.92, fill: { color: C.green } });
    s.addText('Garantías', { x: 0.47, y: 0, w: 7, h: 0.92, fontFace: FT, fontSize: 24, bold: true, color: C.lime, charSpacing: 4, valign: 'middle', margin: 0 });
    img(s, 'logo_light', 10.8, 0.17, 2.22, 0.59);
    const G = [
      ['30', 'años', 'Paneles solares', '30 años en producción de energía\n12 años por defectos de fábrica'],
      ['10', 'años', 'Inversores', ''],
      ['10', 'años', 'Estructura', ''],
      ['2', 'años', 'Materiales eléctricos', ''],
      ['2 – 5', 'años', 'Instalación', '2 años sin contrato de mantenimiento\n5 años con suscripción anual del contrato de mantenimiento'],
    ];
    const card = (g, x, y, w, h) => {
      s.addShape('roundRect', { x, y, w, h, rectRadius: 0.12, fill: { color: 'F1F6EE' } });
      s.addShape('rect', { x, y: y + 0.25, w: 0.09, h: h - 0.5, fill: { color: C.green } });
      s.addText(g[0], { x: x + 0.2, y: y + 0.25, w: 1.75, h: 0.95, fontFace: FT, fontSize: g[0].length > 2 ? 34 : 46, bold: true, color: C.green, align: 'center', valign: 'bottom', margin: 0 });
      s.addText(g[1], { x: x + 0.2, y: y + 1.2, w: 1.75, h: 0.35, fontFace: FB, fontSize: 14, color: '5B7F6A', align: 'center', valign: 'top', margin: 0 });
      if (!g[3]) { s.addText(g[2], { x: x + 2.05, y: y + 0.3, w: w - 2.25, h: h - 0.6, fontFace: FB, fontSize: 20, bold: true, color: C.deep, valign: 'middle', margin: 0 }); return; }
      s.addText(g[2], { x: x + 2.05, y: y + 0.3, w: w - 2.25, h: 0.5, fontFace: FB, fontSize: 18, bold: true, color: C.deep, valign: 'bottom', margin: 0 });
      s.addText(g[3], { x: x + 2.05, y: y + 0.85, w: w - 2.25, h: h - 1.0, fontFace: FB, fontSize: 13, color: '3A3A3A', valign: 'top', margin: 0, lineSpacingMultiple: 1.1 });
    };
    // arriba las dos con detalle (paneles e instalación), abajo las tres cortas
    const x0 = 0.7, gap = 0.3, wTop = (W - 2 * x0 - gap) / 2, wBot = (W - 2 * x0 - 2 * gap) / 3;
    [G[0], G[4]].forEach((g, i) => card(g, x0 + i * (wTop + gap), 1.45, wTop, 2.45));
    [G[1], G[2], G[3]].forEach((g, i) => card(g, x0 + i * (wBot + gap), 4.2, wBot, 2.45));
  }

  // 10 · Casos de éxito
  s = pptx.addSlide(); s.background = { color: C.white };
  title(s, 'Casos de éxito', { x: 0.4, y: 0.2, fontSize: 26, charSpacing: 6, color: C.deep });
  img(s, 'logo_green', 10.9, 0.3, 1.95, 0.45);
  s.addText([{ text: 'CLIENTE: CENTRO COMERCIAL POBLADO PLAZA (PLANTA 196.000 Wp)', options: { bold: true, breakLine: true } }, { text: 'ETAPA: INSTALADO Y EN PROCESO DE TRAMITE ANTE EL OPERADOR DE RED', options: { breakLine: true } }, { text: '(DESPUES DEL TRAMITE PROYECTAMOS FACTURAS CERCANAS A $0)' }], { x: 0.55, y: 0.95, w: 11, h: 0.9, fontFace: FB, fontSize: 12, color: C.ink, margin: 0 });
  ['ANTES', 'DESPUES'].forEach((t, i) => {
    const x = i ? 7.0 : 0.6;
    s.addShape('rect', { x: x - 0.15, y: 2.05, w: 1.25, h: 0.5, fill: { color: C.green } });
    s.addText(t, { x: x - 0.15, y: 2.05, w: 1.25, h: 0.5, fontFace: FB, fontSize: 12, color: C.white, align: 'center', valign: 'middle', margin: 0 });
    img(s, i ? 'despues' : 'antes', x + 0.9, 2.1, 5.3, 4.9);
  });

  // 11 · Casos de éxito (cobro)
  s = pptx.addSlide(); s.background = { color: C.white };
  title(s, 'Casos de éxito', { x: 0.4, y: 0.2, fontSize: 26, charSpacing: 6, color: C.deep });
  img(s, 'logo_green', 10.1, 0.3, 2.6, 0.55);
  s.addText('ASI SE VE EL COBRO EN EL SERVICIO DE FACTURA (después de legalizar el trámite ante el OR)', { x: 0.5, y: 1.05, w: 12, h: 0.4, fontFace: FB, fontSize: 12, bold: true, color: C.ink, margin: 0 });
  img(s, 'caso2a', 0.4, 1.65, 6.0, 5.5);
  img(s, 'caso2b', 6.8, 1.65, 6.0, 5.5);

  // 12 · Consideraciones
  s = pptx.addSlide(); s.background = { color: C.white };
  title(s, 'Consideraciones', { x: 0.45, y: 0.15, fontSize: 26, charSpacing: 6, color: C.deep });
  img(s, 'logo_green', 10.9, 0.3, 1.95, 0.45);
  s.addShape('rect', { x: 0, y: 7.2, w: W, h: 0.3, fill: { color: C.green } });
  s.addText(CONSIDERACIONES.map(t => ({ text: t, options: { bullet: true } })), { x: 0.6, y: 0.95, w: 12.1, h: 6.1, fontFace: FB, fontSize: 11, color: C.ink, margin: 0, paraSpaceAfter: 5, valign: 'top' });

  // 13 · ¿Por qué SALVA ENERGY?: lo que hacemos (izquierda) y en qué se enfocan las soluciones (derecha)
  s = pptx.addSlide(); s.background = { color: C.white };
  s.addShape('rect', { x: 0, y: 0, w: W, h: 0.92, fill: { color: C.green } });
  s.addText('¿Por qué SALVA ENERGY?', { x: 0.47, y: 0, w: 9, h: 0.92, fontFace: FT, fontSize: 24, bold: true, color: C.lime, charSpacing: 4, valign: 'middle', margin: 0 });
  img(s, 'logo_light', 10.8, 0.17, 2.22, 0.59);
  s.addText([{ text: 'En ', options: {} }, { text: 'salva energy', options: { bold: true, color: C.green, fontSize: 26 } }, { text: ':', options: {} }],
    { x: 0.7, y: 1.3, w: 6, h: 0.6, fontFace: FB, fontSize: 20, color: C.ink, valign: 'bottom', margin: 0 });
  ['Diseñamos soluciones energéticas', 'Gestionamos el proyecto integralmente', 'Nos enfocamos en la ingeniería del proyecto y el retorno de la inversión', 'Gestionamos las garantías con respaldo técnico local', 'Brindamos acompañamiento durante toda la operación']
    .forEach((t, i) => {
      const y = 2.2 + i * 0.93;
      s.addShape('ellipse', { x: 0.7, y: y + 0.06, w: 0.52, h: 0.52, fill: { color: C.green } });
      s.addText(String(i + 1), { x: 0.7, y: y + 0.06, w: 0.52, h: 0.52, fontFace: FT, fontSize: 15, bold: true, color: C.lime, align: 'center', valign: 'middle', margin: 0 });
      s.addText(t, { x: 1.45, y, w: 5.2, h: 0.64, fontFace: FB, fontSize: 16, color: C.ink, valign: 'middle', margin: 0 });
      if (i < 4) s.addShape('line', { x: 1.45, y: y + 0.8, w: 5.1, h: 0, line: { color: 'D9E6D3', width: 0.75 } });
    });
  s.addShape('roundRect', { x: 7.15, y: 1.35, w: 5.5, h: 5.55, rectRadius: 0.15, fill: { color: C.green } });
  s.addText('Por eso diseñamos soluciones enfocadas en:', { x: 7.6, y: 1.65, w: 4.7, h: 0.9, fontFace: FT, fontSize: 18, bold: true, color: C.lime, valign: 'top', margin: 0 });
  ['Maximizar el ahorro energético.', 'Reducir riesgos durante la construcción.', 'Garantizar la disponibilidad del sistema.', 'Proteger la inversión durante más de 25 años.', 'Asegurar un retorno financiero sostenible.']
    .forEach((t, i) => {
      const y = 2.75 + i * 0.8;
      s.addText('✓', { x: 7.6, y, w: 0.4, h: 0.55, fontFace: FB, fontSize: 20, bold: true, color: C.lime, valign: 'middle', margin: 0 });
      s.addText(t, { x: 8.1, y, w: 4.25, h: 0.55, fontFace: FB, fontSize: 16, color: C.white, valign: 'middle', margin: 0 });
    });

  // Nuestra promesa de valor
  s = pptx.addSlide(); s.background = { color: C.green };
  s.addShape('ellipse', { x: 8.6, y: 0.9, w: 5.9, h: 5.9, line: { color: C.lime, width: 1.25 } });
  s.addShape('ellipse', { x: 9.45, y: 1.75, w: 4.2, h: 4.2, fill: { color: C.lime, transparency: 82 } });
  s.addShape('ellipse', { x: 10.35, y: 2.65, w: 2.4, h: 2.4, fill: { color: C.white } });
  img(s, 'icon', 10.83, 3.13, 1.44, 1.44);
  s.addText('NUESTRA PROMESA DE VALOR', { x: 0.8, y: 0.9, w: 7.4, h: 0.45, fontFace: FT, fontSize: 14, bold: true, color: C.lime, charSpacing: 5, margin: 0 });
  s.addText([{ text: 'En ', options: {} }, { text: 'salva energy', options: { bold: true, color: C.lime } }, { text: ' diseñamos soluciones energéticas que reducen costos, aumentan la confiabilidad y generan valor durante toda la vida útil del proyecto.', options: {} }],
    { x: 0.8, y: 1.55, w: 7.4, h: 2.0, fontFace: FB, fontSize: 22, color: C.white, valign: 'top', margin: 0, lineSpacingMultiple: 1.15 });
  s.addShape('rect', { x: 0.8, y: 3.95, w: 1.3, h: 0.07, fill: { color: C.lime } });
  s.addText('Porque no se trata solo de instalar paneles solares.', { x: 0.8, y: 4.3, w: 7.4, h: 0.5, fontFace: FB, fontSize: 20, color: 'D9E6D3', margin: 0 });
  s.addText('Se trata de poner el sol a trabajar para ti.', { x: 0.8, y: 4.85, w: 7.6, h: 1.3, fontFace: FT, fontSize: 32, bold: true, color: C.lime, valign: 'top', margin: 0 });
  img(s, 'logo_light', 0.8, 6.6, 1.95, 0.45);

  // 14 · Cierre
  s = pptx.addSlide(); s.background = { color: C.green };
  img(s, 'p14', 0, 0, 4.94, H);
  s.addShape('line', { x: 5.3, y: 0, w: 0, h: H, line: { color: C.mint, width: 0.75, dashType: 'dash' } });
  s.addText('“Somos tu aliado\nEnergético”', { x: 5.7, y: 2.4, w: 7, h: 1.6, fontFace: FT, fontSize: 32, bold: true, color: C.white, margin: 0 });
  img(s, 'logo_light', 10.9, 6.5, 1.95, 0.45);

  return pptx;
}

const CONSIDERACIONES = [
  'La estructura de cubierta deberá contar una reserva de carga muerta suficiente para la instalación de módulos solares',
  'Para evitar perforar la cubierta y problemas futuros de impermeabilización de la misma, la cubierta deberá contar con elementos de fijación para el anclaje de los paneles',
  'El cliente deberá entregar el área destinada para la instalación del SSF libre de obstáculos y obstrucciones, limpia y con el sistema de impermeabilización y desagüe finalizado y probado y con los elementos de fijación instalados de acuerdo con el punto anterior.',
  'Obras civiles no son asumidas por SALVA ENERGY. No incluye sobrestructura ni dados en concreto.',
  'Las cubiertas donde se instalarán los paneles deberán contar con accesos, líneas de vida y puntos de anclaje para un trabajo en alturas seguro.',
  'El cliente deberá suministrar el punto de conexión a internet Ethernet para el monitoreo del sistema fotovoltaico',
  'La cubierta debe disponer de un Sistema de Protección contra Rayos de acuerdo con lo dispuesto en el Artículo 16 del Reglamento Técnico de Instalaciones Eléctricas – RETIE (Res. 90708 de agosto 30 de 2013 con sus ajustes),',
  'La cubierta/techo/área donde se instalarán los módulos del sistema solar fotovoltaico debe contar con un punto hidráulico por cada cubierta cercano al sistema para realizar la limpieza de esta con agua',
  'El cliente deberá proporcionar un lugar seguro para la ubicación de los inversores',
  'Para poder obtener los ahorros por medio de la exportación de energía, es necesario la aprobación del operador de red para que pueda iniciar la exportación.',
  'Planta solar on-grid (con inversor hibrido compatible con baterías), sin embargo la planta operara siempre y cuando se encuentre en sincronismo con la red eléctrica. En caso de falla de la red eléctrica, no entrega energía porque no tiene baterías.',
  'No se encuentran incluidos trabajos de independización de la medida de zonas comunes, en caso de requerirse',
];


const UPME_DEF = [[10, 40, 0.5], [41, 80, 1.3], [81, 150, 1.5], [151, 230, 1.6], [231, 300, 1.9], [301, 350, 2.1], [351, 400, 2.2]];
function upmeTabla(R) {
  for (const name of SHEETS) {
    const cs = R.cells(name); if (!cs.length) continue;
    const at = {}; cs.forEach(x => { at[x.r + ',' + x.c] = x.v; });
    for (const h of cs.filter(x => typeof x.v === 'string' && /tr[aá]mites?\s*(ante\s*(la\s*)?)?upme/i.test(x.v))) {
      const tramos = [];
      for (let r = h.r + 1; r <= h.r + 16; r++) {
        const row = cs.filter(x => x.r === r).sort((a, b) => a.c - b.c);
        const ia = row.findIndex(x => typeof x.v === 'string' && /^\s*a\s*$/i.test(x.v));
        if (ia < 0) { if (tramos.length) break; continue; }
        const lo = row.slice(0, ia).reverse().find(x => typeof x.v === 'number'), rest = row.slice(ia + 1).filter(x => typeof x.v === 'number');
        if (lo && rest.length >= 2 && rest[0].v > lo.v) tramos.push([lo.v, rest[0].v, rest[1].v]);
        else if (tramos.length) break;
      }
      if (tramos.length >= 2) return { tramos, fuente: `${name} · tabla Trámites UPME` };
    }
  }
  return { tramos: UPME_DEF, fuente: 'tabla Trámites UPME (valores por defecto)' };
}
function upmeCosto(inversion, tramos) {
  if (!(inversion > 0) || !tramos.length) return 0;
  const m = inversion / 1e6, t = [...tramos].sort((a, b) => a[0] - b[0]);
  let i = t.findIndex(x => m <= x[1]); if (i < 0) i = t.length - 1;
  return i === 0 ? 800000 : Math.round(t[i][2] * 1e6);
}

if (typeof module !== 'undefined') module.exports = { SHEETS, sheetNamesToRead, extract, build, fmt, money };
