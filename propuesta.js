/* Lee una propuesta ya hecha (PowerPoint .pptx o PDF) y arma el mismo objeto D que extract() saca del Excel.
   Los dos formatos se convierten a «páginas» con textos ubicados en pulgadas (diapositiva de 13,33 de ancho);
   de ahí en adelante todo se busca por su título o etiqueta, no por posición fija ni por número de diapositiva.
   Lo que no está en la propuesta queda vacío y se avisa: nunca se inventa. */
const PROP_LIBS = {
  zip: 'https://cdnjs.cloudflare.com/ajax/libs/jszip/3.10.1/jszip.min.js',
  pdf: 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js',
  pdfWorker: 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js',
  ocr: 'https://cdn.jsdelivr.net/npm/tesseract.js@5.1.1/dist/tesseract.min.js',
};
const PROP_MARCA = 'SALVA1:'; // datos de las gráficas que esta página guarda dentro de sus PDF
const loadLib = (url, ok) => ok() ? Promise.resolve() : new Promise((res, rej) => {
  const s = document.createElement('script'); s.src = url; s.onload = () => res();
  s.onerror = () => rej(new Error('no cargó una librería de lectura; revisa el internet y vuelve a intentar')); document.head.appendChild(s);
});
// sin tildes, sin espacios y en minúscula: así también sirven los títulos con letras separadas («V a l o r»)
const sq = s => String(s).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().replace(/[\s\u00a0]+/g, '');
const limpio = s => String(s).replace(/[\s\u00a0]+/g, ' ').trim();
const RE_NUM = /-?\d+(?:[.,]\d+)*/;
/* 1.418 y 1,418 → miles; 3,6 y 3.6 → decimales; 0,907 → decimal */
function pnum(t) {
  const m = String(t).match(RE_NUM); if (!m) return null;
  let s = m[0]; const neg = s[0] === '-'; if (neg) s = s.slice(1);
  if (s.includes('.') && s.includes(',')) { const dec = s.lastIndexOf(',') > s.lastIndexOf('.') ? ',' : '.'; s = s.split(dec === ',' ? '.' : ',').join('').replace(dec, '.'); }
  else if (/^[1-9]\d{0,2}([.,]\d{3})+$/.test(s)) s = s.replace(/[.,]/g, '');
  else s = s.replace(',', '.');
  const v = parseFloat(s); return isFinite(v) ? (neg ? -v : v) : null;
}

/* ------------------------------------------------------------ PowerPoint → páginas */
async function paginasPptx(buf) {
  await loadLib(PROP_LIBS.zip, () => window.JSZip);
  let zip; try { zip = await JSZip.loadAsync(buf); } catch (e) { throw new Error('el archivo está dañado o no es un PowerPoint .pptx'); }
  const xml = async p => { const f = zip.file(p); return f ? new DOMParser().parseFromString(await f.async('string'), 'application/xml') : null; };
  const all = (n, t) => n ? [...n.getElementsByTagNameNS('*', t)] : [];
  const kid = (n, t) => n ? [...n.children].find(c => c.localName === t) : null;
  const rels = async p => {
    const d = await xml(p.replace(/([^/]+)$/, '_rels/$1.rels')), out = {}, base = p.split('/').slice(0, -1);
    all(d, 'Relationship').forEach(r => {
      if (r.getAttribute('TargetMode') === 'External') return;
      const t = r.getAttribute('Target'), parts = t[0] === '/' ? [] : [...base];
      t.split('/').forEach(x => { if (x === '..') parts.pop(); else if (x && x !== '.') parts.push(x); });
      out[r.getAttribute('Id')] = { path: parts.join('/'), type: r.getAttribute('Type') || '' };
    });
    return out;
  };
  const rid = (n, name) => n && [...n.attributes].filter(a => a.localName === name && /relationships/.test(a.namespaceURI || '')).map(a => a.value)[0];
  const pres = await xml('ppt/presentation.xml'); if (!pres) throw new Error('no es un PowerPoint .pptx válido');
  const pr = await rels('ppt/presentation.xml');
  const size = all(pres, 'sldSz')[0], K = 13.333 / (+(size && size.getAttribute('cx')) || 12192000);
  const paths = all(pres, 'sldId').map(n => (pr[rid(n, 'id')] || {}).path).filter(Boolean);
  // renglones de un cuerpo de texto (los vacíos cuentan como separación)
  const renglones = body => all(body, 'p').filter(p => /\/main$/.test(p.namespaceURI)).map(p => {
    let s = ''; const w = n => [...n.children].forEach(c => { if (c.localName === 't') s += c.textContent; else if (c.localName === 'br') s += '\n'; else if (c.localName !== 'pPr' && c.localName !== 'rPr') w(c); });
    w(p); return s;
  }).join('\n').split(/[\n\v]/);
  const pages = [];
  for (const path of paths) {
    const doc = await xml(path); if (!doc || doc.documentElement.getAttribute('show') === '0') continue;
    const rl = await rels(path), pg = { items: [], charts: [], pics: [], n: pages.length + 1 };
    const put = (lines, x, y, w, lh = 0.3) => lines.forEach((t, i) => { if (limpio(t)) pg.items.push({ s: limpio(t), x, y: y + i * lh, w, h: 0.2 }); });
    const walk = async (node, T) => {
      for (const n of [...node.children]) {
        const xf = all(kid(n, n.localName === 'grpSp' ? 'grpSpPr' : 'spPr') || kid(n, 'xfrm') || n, 'xfrm')[0] || kid(n, 'xfrm');
        const off = kid(xf, 'off'), ext = kid(xf, 'ext');
        const g = off && ext ? { x: +off.getAttribute('x'), y: +off.getAttribute('y'), w: +ext.getAttribute('cx'), h: +ext.getAttribute('cy') } : null;
        const b = g ? { x: T.x + g.x * T.kx, y: T.y + g.y * T.ky, w: g.w * T.kx, h: g.h * T.ky } : { x: 0.5, y: 0.3, w: 9, h: 1 };
        if (n.localName === 'grpSp') {
          const co = kid(xf, 'chOff'), ce = kid(xf, 'chExt');
          if (!g || !co || !ce) { await walk(n, T); continue; }
          const kx = b.w / (+ce.getAttribute('cx') || 1), ky = b.h / (+ce.getAttribute('cy') || 1);
          await walk(n, { kx, ky, x: b.x - co.getAttribute('x') * kx, y: b.y - co.getAttribute('y') * ky });
        } else if (n.localName === 'AlternateContent') {
          const c = kid(n, 'Choice') || kid(n, 'Fallback'); if (c) await walk(c, T);
        } else if (n.localName === 'sp') {
          const tb = kid(n, 'txBody'); if (tb) put(renglones(tb), b.x, b.y, b.w);
        } else if (n.localName === 'pic') {
          const bl = all(n, 'blip')[0], r = rl[rid(bl, 'embed')], sr = all(n, 'srcRect')[0];
          const c = k => (sr && +sr.getAttribute(k) || 0) / 1e5;
          if (r) pg.pics.push({ ...b, path: r.path, crop: { l: c('l'), t: c('t'), r: c('r'), b: c('b') } });
        } else if (n.localName === 'graphicFrame') {
          const tbl = all(n, 'tbl')[0], ch = all(n, 'chart').find(c => rid(c, 'id')), dg = all(n, 'relIds')[0];
          if (tbl) {
            const cw = all(tbl, 'gridCol').map(c => +c.getAttribute('w') * T.kx); let y = b.y;
            all(tbl, 'tr').forEach(tr => {
              const cells = [...tr.children].filter(c => c.localName === 'tc').map(c => renglones(kid(c, 'txBody'))); let x = b.x;
              cells.forEach((ls, i) => { put(ls, x, y + 0.01, cw[i] || 1, 0.17); x += cw[i] || 0; });
              y += Math.max((+tr.getAttribute('h') || 0) * T.ky, 0.17 * Math.max(1, ...cells.map(l => l.length)) + 0.03);
            });
          } else if (ch) {
            const cx = await xml(rl[rid(ch, 'id')].path); if (!cx) continue;
            const pts = p => { if (!p) return []; const lv = all(p, 'lvl')[0] || p, out = []; all(lv, 'pt').forEach(t => { out[+t.getAttribute('idx')] = (kid(t, 'v') || {}).textContent; }); const nn = +((all(p, 'ptCount')[0] || { getAttribute: () => 0 }).getAttribute('val')); out.length = Math.max(out.length, Math.min(nn, 60)); return Array.from(out, v => v == null ? '' : v); };
            const title = all(kid(all(cx, 'chart')[0], 'title'), 't').map(t => t.textContent).join('');
            pg.charts.push({ ...b, title, series: all(cx, 'ser').map(s => ({ name: limpio(all(kid(s, 'tx'), 'v').map(v => v.textContent).join(' ')), labels: pts(kid(s, 'cat')), values: pts(kid(s, 'val')).map(v => v === '' ? null : +v) })) });
          } else if (dg) { // SmartArt
            const d = await xml((rl[rid(dg, 'dm')] || {}).path || '');
            const ls = all(d, 'pt').map(p => kid(p, 't')).filter(Boolean).flatMap(renglones).filter(limpio);
            put(ls, b.x, b.y, b.w, 0.5);
          }
        }
      }
    };
    await walk(all(doc, 'spTree')[0], { x: 0, y: 0, kx: K, ky: K });
    pages.push(pg);
  }
  const mime = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', webp: 'image/webp' };
  const foto = async p => {
    const t = mime[p.path.split('.').pop().toLowerCase()], f = zip.file(p.path); if (!t || !f) return null;
    const im = new Image(); im.src = `data:${t};base64,` + await f.async('base64');
    try { await im.decode(); } catch (e) { return null; }
    const W = im.naturalWidth, H = im.naturalHeight, c = p.crop, cw = W * (1 - c.l - c.r), ch = H * (1 - c.t - c.b);
    if (!(cw > 0 && ch > 0)) return null;
    if (!(c.l || c.t || c.r || c.b) && W <= 2400) return { data: im.src, w: W, h: H };
    return recorte(im, W * c.l, H * c.t, cw, ch);
  };
  return { pages, foto, charts: null };
}
function recorte(src, x, y, w, h) {
  const k = Math.min(1, 2400 / w), c = document.createElement('canvas'); c.width = Math.max(1, Math.round(w * k)); c.height = Math.max(1, Math.round(h * k));
  const g = c.getContext('2d'); g.fillStyle = '#fff'; g.fillRect(0, 0, c.width, c.height); g.drawImage(src, x, y, w, h, 0, 0, c.width, c.height);
  return { data: c.toDataURL('image/png'), w: c.width, h: c.height };
}

/* ------------------------------------------------------------ PDF → páginas */
async function paginasPdf(buf, aviso) {
  await loadLib(PROP_LIBS.pdf, () => window.pdfjsLib);
  pdfjsLib.GlobalWorkerOptions.workerSrc = PROP_LIBS.pdfWorker;
  const pdf = await pdfjsLib.getDocument({ data: buf, isEvalSupported: false }).promise;
  let charts = null;
  try { const k = ((await pdf.getMetadata()).info || {}).Keywords || ''; if (k.startsWith(PROP_MARCA)) charts = JSON.parse(k.slice(PROP_MARCA.length)); } catch (e) { charts = null; }
  const OPS = pdfjsLib.OPS, mul = (a, b) => [a[0] * b[0] + a[2] * b[1], a[1] * b[0] + a[3] * b[1], a[0] * b[2] + a[2] * b[3], a[1] * b[2] + a[3] * b[3], a[0] * b[4] + a[2] * b[5] + a[4], a[1] * b[4] + a[3] * b[5] + a[5]];
  const pages = [], canv = {};
  const render = async (n, ancho = 2560) => {
    if (canv[n]) return canv[n];
    const p = await pdf.getPage(n), v = p.getViewport({ scale: ancho / p.getViewport({ scale: 1 }).width }), c = document.createElement('canvas');
    c.width = Math.round(v.width); c.height = Math.round(v.height);
    await p.render({ canvasContext: c.getContext('2d'), viewport: v }).promise; return (canv[n] = c);
  };
  for (let n = 1; n <= pdf.numPages; n++) {
    aviso(`Leyendo la propuesta: página ${n} de ${pdf.numPages}…`);
    const p = await pdf.getPage(n), vp = p.getViewport({ scale: 1 }), K = 13.333 / vp.width, pg = { items: [], charts: [], pics: [], n, H: vp.height * K };
    const raw = (await p.getTextContent()).items.filter(i => i.str && i.str.trim()).map(i => {
      const t = mul(vp.transform, i.transform), h = Math.hypot(t[2], t[3]) * K, rot = Math.abs(t[1]) > Math.abs(t[0]);
      return rot ? { s: i.str, x: t[4] * K - h, y: (t[5] - (t[1] < 0 ? i.width : 0)) * K, w: h, h: i.width * K, rot } : { s: i.str, x: t[4] * K, y: t[5] * K - h, w: i.width * K, h };
    });
    pg.items = unir(raw);
    // fotos de la página: caja de cada imagen
    const ol = await p.getOperatorList(); let m = [1, 0, 0, 1, 0, 0]; const st = [];
    ol.fnArray.forEach((f, i) => {
      const a = ol.argsArray[i];
      if (f === OPS.save) st.push(m); else if (f === OPS.restore) m = st.pop() || m; else if (f === OPS.transform) m = mul(m, a);
      else if (f === OPS.paintFormXObjectBegin) { st.push(m); if (a && a[0]) m = mul(m, a[0]); } else if (f === OPS.paintFormXObjectEnd) m = st.pop() || m;
      else if (f === OPS.paintImageXObject || f === OPS.paintInlineImageXObject || f === OPS.paintJpegXObject) {
        const q = mul(vp.transform, m), xs = [q[4], q[4] + q[0], q[4] + q[2], q[4] + q[0] + q[2]], ys = [q[5], q[5] + q[1], q[5] + q[3], q[5] + q[1] + q[3]];
        const x = Math.max(0, Math.min(...xs)), y = Math.max(0, Math.min(...ys)), b = { x: x * K, y: y * K, w: (Math.min(vp.width, Math.max(...xs)) - x) * K, h: (Math.min(vp.height, Math.max(...ys)) - y) * K };
        if (b.w * b.h > 0.85 * 13.333 * pg.H) pg.raster = true; else if (!pg.pics.some(o => Math.abs(o.x - b.x) + Math.abs(o.y - b.y) + Math.abs(o.w - b.w) + Math.abs(o.h - b.h) < 0.3)) pg.pics.push(b);
      }
    });
    pages.push(pg); p.cleanup();
  }
  // PDF hecho solo de imágenes (como los que descargaba antes esta página): se reconoce el texto
  const mudas = pages.filter(p => p.raster && p.items.map(i => i.s).join('').length < 15);
  let ocr = false;
  if (mudas.length > pages.length / 2) {
    ocr = true; aviso('Este PDF es solo imágenes. Preparando el reconocimiento de texto…');
    await loadLib(PROP_LIBS.ocr, () => window.Tesseract);
    const w = await Tesseract.createWorker('spa');
    try {
      for (const pg of mudas) {
        aviso(`Reconociendo el texto: página ${pg.n} de ${pages.length} (puede tardar un par de minutos)…`);
        const c = await render(pg.n), k = 13.333 / c.width, ws = [];
        const sumar = (nuevas) => { const previas = ws.slice(); ws.push(...nuevas.filter(o => !previas.some(q => q.b.x0 < o.b.x1 && q.b.x1 > o.b.x0 && q.b.y0 < o.b.y1 && q.b.y1 > o.b.y0))); };
        // dos pasadas (texto suelto y por bloques): cada una encuentra celdas que la otra se salta
        for (const modo of ['12', '3']) {
          await w.setParameters({ tessedit_pageseg_mode: modo, preserve_interword_spaces: '1' });
          sumar((await w.recognize(c)).data.words.filter(o => o.confidence > 25 && o.text.trim()).map(o => ({ s: o.text, b: o.bbox })));
        }
        // las tablas de precios y los beneficios se leen otra vez de cerca, que es donde un dato perdido cuesta más
        const tt = sq(ws.map(o => o.s).join(' ')), zonas = /pvantes|valordelaplanta|suministrode/.test(tt) ? [[2.5, 1.2, 5.2, 2.5], [7.3, 1.2, 1.6, 2.5], [9.0, 1.2, 1.6, 2.5], [6.75, 4.15, 2.25, 2.4], [9.05, 4.15, 0.85, 2.4], [10.0, 4.15, 1.4, 2.4], [11.5, 4.15, 1.5, 2.4]] : /upme|tributari|depreciaci|exclusi/.test(tt) ? [[3.9, 1.0, 5.3, 1.1], [3.9, 2.75, 5.3, 1.1], [3.9, 4.5, 5.3, 1.1]] : [];
        for (const [zx, zy, zw, zh] of zonas) {
          await w.setParameters({ tessedit_pageseg_mode: '6' });
          const f = 1.6, z = document.createElement('canvas'); z.width = zw / k * f; z.height = zh / k * f;
          const zg = z.getContext('2d'); zg.imageSmoothingQuality = 'high'; zg.drawImage(c, zx / k, zy / k, zw / k, zh / k, 0, 0, z.width, z.height);
          sumar((await w.recognize(z)).data.words.filter(o => o.confidence > 40 && o.text.trim()).map(o => ({ s: o.text, b: { x0: o.bbox.x0 / f + zx / k, x1: o.bbox.x1 / f + zx / k, y0: o.bbox.y0 / f + zy / k, y1: o.bbox.y1 / f + zy / k } })));
        }
        pg.items = unir(ws.map(o => ({ s: o.s, x: o.b.x0 * k, y: o.b.y0 * k, w: (o.b.x1 - o.b.x0) * k, h: (o.b.y1 - o.b.y0) * k })), 0.13);
        delete canv[pg.n];
        const t = sq(pg.items.map(i => i.s).join(' '));
        if (/garantias.*paneles|casosdeexito|consideraciones|porquesalva/.test(t)) break; // de ahí en adelante es texto fijo
      }
    } finally { await w.terminate(); }
  }
  const caja = async (n, b) => { const c = await render(n), k = c.width / 13.333; return recorte(c, Math.max(0, b.x) * k, Math.max(0, b.y) * k, Math.min(b.w, 13.333 - Math.max(0, b.x)) * k, Math.min(b.h, c.height / k - Math.max(0, b.y)) * k); };
  return { pages, charts, caja, ocr, foto: (p, n) => caja(n, p) };
}
// junta los pedazos de un mismo renglón que van pegados
function unir(raw, gapFijo) {
  const rot = raw.filter(i => i.rot), its = raw.filter(i => !i.rot).sort((a, b) => (a.y + a.h) - (b.y + b.h));
  const lines = []; its.forEach(i => { const b = i.y + i.h, l = lines.find(l => Math.abs(l.b - b) < Math.min(l.h, i.h) * 0.35); if (l) l.a.push(i); else lines.push({ b, h: i.h, a: [i] }); });
  const out = [];
  lines.forEach(l => { let c = null; l.a.sort((a, b) => a.x - b.x).forEach(i => {
    const g = c ? i.x - (c.x + c.w) : 9, max = gapFijo || Math.max(i.h, c ? c.h : 0) * 0.45;
    if (c && g < max && g > -0.1) { c.s += (g > (gapFijo ? 0 : i.h * 0.12) && !/\s$/.test(c.s) && !/^\s/.test(i.s) ? ' ' : '') + i.s; c.w = i.x + i.w - c.x; c.y = Math.min(c.y, i.y); c.h = Math.max(c.h, i.h); }
    else { c = { ...i }; out.push(c); }
  }); });
  out.forEach(i => { i.s = limpio(i.s); }); return out.filter(i => i.s).concat(rot);
}

/* ------------------------------------------------------------ páginas → D */
const MES_RE = /^(ene|jan|feb|mar|abr|apr|may|jun|jul|ago|aug|sep|sept|oct|nov|dic|dec)[a-z]*[-/ .]+(\d{2,4})$/i;
const MES_ES = { jan: 'Ene', apr: 'Abr', aug: 'Ago', dec: 'Dic' };
const mesTxt = s => { const m = String(s).trim().match(MES_RE); if (!m) return +s > 20000 ? mesLabel(+s) : String(s); const k = m[1].slice(0, 3).toLowerCase(); return (MES_ES[k] || k[0].toUpperCase() + k.slice(1)) + '-' + m[2].slice(-2); };

async function leerPropuesta(file, aviso = () => {}) {
  const buf = new Uint8Array(await file.arrayBuffer()), esPdf = /\.pdf$/i.test(file.name);
  const doc = esPdf ? await paginasPdf(buf, aviso) : await paginasPptx(buf);
  aviso('Ordenando los datos de la propuesta…');
  const P = doc.pages, src = {}, avisos = [];
  P.forEach(p => { p.items.sort((a, b) => a.y - b.y || a.x - b.x); p.t = sq(p.items.filter(i => !i.rot).map(i => i.s).join(' ')); });
  const cx = i => i.x + i.w / 2, cy = i => i.y + i.h / 2;
  const tab = p => sq(p.items.filter(i => !i.rot && i.x < 3.6 && i.y < 3.1).map(i => i.s).join(' '));
  const serie = (p, re) => { for (const c of p ? p.charts : []) { const s = c.series.find(s => re.test(sq(s.name))); if (s) return s; } return null; };
  const find = f => P.find(f);
  const pg = {
    cover: find(p => /conceptual/.test(p.t) && /fotovoltaico/.test(p.t) && p.n <= 4),
    ener: find(p => serie(p, /costoenerg/) || /costodelaenergia|costoenergiaultimo/.test(p.t)),
    area: find(p => /area(disponible|requerida)/.test(p.t)), tr: find(p => /capacidaddeltr/.test(p.t)),
    size: find(p => /paneles/.test(p.t) && /promedioproduccion|autoconsum/.test(p.t) && /kwh/.test(p.t)), fact: find(p => /veria?lafactura/.test(p.t)),
    valor: find(p => /valordelaplanta|pvantes(de)?iva/.test(p.t)),
    ind: find(p => (/indicadores/.test(tab(p)) && !/financiamiento/.test(tab(p))) || /ahorrosanualesestimados/.test(p.t)), fin: find(p => /indicadores/.test(tab(p)) && /financiamiento/.test(tab(p))),
    ben: find(p => (/beneficios/.test(tab(p)) && /tributarios/.test(tab(p))) || /(exclusion|devolucion)deliva|depreciacionacelerada/.test(p.t)),
  };
  if (!pg.size && !pg.valor && !pg.ind) throw new Error('no parece una propuesta de Salva Energy: no encontré «Tamaño del Sistema», «Valor de la Planta Solar» ni «Indicadores económicos»');
  const D = { s3: { meses: [], costo: [], consumo: [], unidad: 'miles', costoAnual: null }, s4: { areaDisp: null, areaReq: null, nota: '' },
    s5: { np: null, pm: null, potencia: null, inversor: '', produccion: null, consumo: null, cubrimiento: null, horaConsumo: [], horaProd: [], importada: null, importadaPct: null, excedentes: null, excedentesPct: null, autoconsumo: null, autoconsumoPct: null, anual: null, co2: null },
    s6: { meses: [], actual: [], costoESFV: [], futura: [], ahorro: [] }, s7: { detalle: [], flujo: [], total: [0, 0] },
    s8: { anios: [], acum: [], vc: { actual: [null, null], esf: [null, null], ahorro: [null, null], pct: [null, null] }, omAnual: null, om5: null, ahorroAnual: null, ahorro10: null, retorno: null, cuota: null, condiciones: '' },
    s9: { iva: null, renta: null, dep: null, upme: '' }, fin: { vc: { actual: [null, null], esf: [null, null], ahorro: [null, null], pct: [null, null] }, anios: [], acum: [], ahorro5: null }, missing: [], img: {}, src, origen: esPdf ? 'PDF' : 'PowerPoint' };
  const set = (path, v, p, extra) => { if (v == null || v === '' || (typeof v === 'number' && !isFinite(v))) return; const k = path.split('.'); k.slice(0, -1).reduce((o, x) => o[x], D)[k.at(-1)] = v; src[path] = `${esPdf ? 'PDF · página' : 'PowerPoint · diapositiva'} ${p.n}${extra ? ' · ' + extra : ''}`; };
  const texto = (p, f = () => true) => p.items.filter(i => !i.rot && f(i)).map(i => i.s).join('\n');
  const cifra = i => !i.rot && RE_NUM.test(i.s);
  // valor a la derecha de una etiqueta, el que esté más a su altura
  const alLado = (p, re, ok = cifra, maxX = 14) => { const l = p.items.find(i => !i.rot && re.test(sq(i.s))); if (!l) return null;
    return p.items.filter(i => i !== l && !i.rot && ok(i) && i.x > l.x + 0.3 && cx(i) > l.x + l.w * 0.7 && i.x < maxX && Math.abs(cy(i) - cy(l)) < 0.2).sort((a, b) => Math.abs(cy(a) - cy(l)) - Math.abs(cy(b) - cy(l)) || a.x - b.x)[0] || (/\d{4}|\d[.,]\d/.test(l.s) ? { ...l, s: l.s.replace(/en\s*\d+\s*años/i, '').replace(/O&M/i, '') } : null); };

  // Portada: bloques de la franja derecha (tipo de sistema, cliente, ubicación)
  const portada = { sistema: '', cliente: '', ubicacion: '' };
  if (pg.cover) {
    const bl = []; let last = null;
    pg.cover.items.filter(i => !i.rot && i.x > 9 && i.y > 0.9).forEach(i => { if (last && cy(i) - cy(last) < Math.max(0.36, last.h * 1.75)) bl[bl.length - 1] += ' ' + i.s; else bl.push(i.s); last = i; });
    const b = bl.map(limpio).filter(s => /[a-záéíóú]{2}/i.test(s) && !/^salva ?energy$/i.test(s));
    if (b.length && /^(sistema|on.?grid|off.?grid|h[ií]brido|planta solar)/i.test(b[0])) portada.sistema = b.shift();
    if (b.length) portada.cliente = b.shift().replace(/^residencial\s+(?=\S)/i, '');
    if (/^(residencial|comercial|industrial)$/i.test(portada.cliente)) portada.cliente = '';
    portada.ubicacion = b.join(', ');
  }
  // Área y transformador
  if (pg.area) { const t = texto(pg.area).replace(/\n/g, ' ');
    const a = re => { const m = t.match(re); return m ? pnum(m[1]) : null; };
    set('s4.areaDisp', a(/[áa]rea disponible\D{0,12}([\d.,]+)/i), pg.area); set('s4.areaReq', a(/[áa]rea requerida\D{0,12}([\d.,]+)/i), pg.area); }
  if (pg.tr) { const m = texto(pg.tr).replace(/\n/g, ' ').match(/capacidad del TR\D{0,6}([\d.,]+)/i); if (m) D.trKva = String(pnum(m[1])).replace('.', ','); }
  // Tamaño del sistema
  const E = { panel: null, inversores: [], oferta: null, share: 0 };
  const marcaDe = d => { const m = (d.match(/trina|jinko|longi|ja solar|canadian|risen|astronergy|goodwe|growatt|huawei|fronius|deye|solis|victron|sma\b/i) || [''])[0].toLowerCase(); return ({ goodwe: 'GoodWe', longi: 'LONGi', 'ja solar': 'JA Solar', sma: 'SMA' })[m] || m.replace(/^\w/, c => c.toUpperCase()); };
  if (pg.size) {
    const p = pg.size, izq = texto(p, i => i.x < 5.9 && i.y > 1.2), T = izq.replace(/\n/g, ' ');
    const m = T.match(/(\d[\d.]*)\s*(?:paneles|m[óo]dulos)\D*?(\d{3})\s*W/i);
    if (m) { set('s5.np', pnum(m[1]), p); set('s5.pm', +m[2], p); E.panel = { q: pnum(m[1]), w: m[2], bifacial: /bifacial/i.test(T), marca: '' }; }
    const invs = (izq.replace(/^.*paneles[^\n]*?\d{3}\s*W[p]?\b[ ,]*/im, '').match(/\b\d+\s*x?\s*(?:micro)?inv[^\n]*/gi) || []).map(s => limpio(s).replace(/[,;.]$/, ''));
    set('s5.inversor', invs.join(' / '), p);
    invs.forEach(d => E.inversores.push({ q: parseInt(d, 10), kw: (d.match(/(\d+[.,]?\d*)\s*kw/i) || [])[1], fase: /trif|\b3 ?f/i.test(d) ? 'trifásico' : /bif[aá]s|\b2 ?f/i.test(d) ? 'bifásico' : /monof|\b1 ?f/i.test(d) ? 'monofásico' : '', hibrido: /h[ií]brid/i.test(d), marca: marcaDe(d) }));
    const w = T.match(/([\d.,]+)\s*(k?)\s*Wp/i); if (w) set('s5.potencia', pnum(w[1]) * (w[2] ? 1000 : 1), p);
    // «6,6 kWp» viene redondeado: si coincide con paneles × potencia, se usa el valor exacto
    if (w && w[2] && m && Math.abs(pnum(m[1]) * m[2] - D.s5.potencia) <= 50.01) D.s5.potencia = pnum(m[1]) * m[2];
    if (D.s5.potencia == null && m) { D.s5.potencia = pnum(m[1]) * m[2]; src['s5.potencia'] = 'Calculado: paneles × potencia'; }
    const v = re => { const x = T.match(re); return x ? pnum(x[1]) : null; };
    // recuadros sobre la gráfica: la cifra con «kWh» debajo del título
    const nota = re => { const l = p.items.find(i => !i.rot && i.x > 6 && re.test(sq(i.s))); if (!l) return null; const d = p.items.filter(i => !i.rot && i.y >= l.y && i.y < l.y + 0.75 && Math.abs(i.x - l.x) < 0.5 && /\d.*kwh/i.test(i.s))[0]; return d ? pnum(d.s) : null; };
    set('s5.produccion', v(/promedio producci[óo]n\D{0,6}([\d.,]+)/i), p); set('s5.consumo', v(/promedio consumo red\D{0,20}([\d.,]+)/i), p);
    set('s5.excedentes', v(/excedentes\D{0,6}([\d.,]+)/i) ?? nota(/^excedentes/), p); set('s5.autoconsumo', v(/autoconsumo\D{0,6}([\d.,]+)/i) ?? nota(/^autoconsum/), p);
    set('s5.importada', v(/importaci[óo]n futura\D{0,6}([\d.,]+)/i) ?? nota(/^energiaimportada/), p);
    const S = D.s5, r = (a, b) => a != null && b ? a / b : null;
    S.importadaPct = r(S.importada, S.consumo); S.excedentesPct = r(S.excedentes, S.produccion); S.autoconsumoPct = r(S.autoconsumo, S.consumo);
    const der = texto(p, i => i.x >= 5.9).replace(/\n/g, ' '), cb = der.match(/cubrimiento del consumo\D{0,4}(\d+)\s*%/i), an = der.match(/producci[óo]n anual estimada\D{0,4}([\d.,]+)/i), co = der.match(/reducci[óo]n CO.?\s*:?\s*([\d.,]+)\s*ton/i);
    const calc = (k, x) => { if (S[k] == null && x != null) { S[k] = x; src['s5.' + k] = 'Calculado con la producción y el consumo'; } };
    if (cb) set('s5.cubrimiento', cb[1] / 100, p); if (an) set('s5.anual', pnum(an[1]), p); if (co) set('s5.co2', pnum(co[1]), p);
    calc('cubrimiento', r(S.produccion, S.consumo)); calc('anual', S.produccion != null ? S.produccion * 12 : null); calc('co2', S.anual != null ? S.anual * 0.64 / 1000 : null);
    const a = serie(p, /consumohorario/), b = serie(p, /produccionhoraria/); if (a && b) { S.horaConsumo = a.values.slice(0, 24).map(n0); S.horaProd = b.values.slice(0, 24).map(n0); }
    if (S.np && S.pm && S.potencia && Math.abs(S.np * S.pm / S.potencia - 1) > 0.02) avisos.push(`${fmt(S.np)} paneles de ${S.pm} W dan ${fmt(S.np * S.pm)} Wp, pero la propuesta dice ${fmt(S.potencia)} Wp`);
  }
  // Energía tradicional
  if (pg.ener) {
    const p = pg.ener, c = serie(p, /costoenerg/), k = serie(p, /consumoactual/), t = texto(p).replace(/\n/g, ' ');
    if (c) { const L = [c, k].filter(Boolean).map(s => s.labels).sort((a, b) => b.length - a.length)[0], n = Math.min(13, L.length || 13);
      D.s3.meses = L.slice(0, n).map(mesTxt); D.s3.costo = c.values.slice(0, n).map(n0); D.s3.consumo = k ? k.values.slice(0, n).map(n0) : Array(n).fill(0);
    } else { // PDF: etiquetas de las barras sobre cada mes
      const ms = p.items.filter(i => MES_RE.test(i.s)).sort((a, b) => a.x - b.x), paso = ms.length > 1 ? cx(ms[1]) - cx(ms[0]) : 0;
      const vs = ms.map(m => p.items.filter(i => !i.rot && /^\$?\s*[\d.,]+$/.test(i.s) && i.y < m.y && Math.abs(cx(i) - cx(m)) < paso * 0.45).sort((a, b) => Math.abs(cx(a) - cx(m)) - Math.abs(cx(b) - cx(m)))[0]);
      if (ms.length >= 12 && vs.every(Boolean)) { D.s3.meses = ms.map(m => mesTxt(m.s)); D.s3.costo = vs.map(i => pnum(i.s)); }
    }
    const cs = D.s3.costo.filter(Boolean), avg = cs.reduce((a, b) => a + b, 0) / (cs.length || 1), mill = /millones de pesos/i.test(t + ' ' + p.charts.map(c => c.title).join(' ')) || (c && /mcop|millon/.test(sq(c.name))) || (avg > 0 && avg < 100);
    D.s3.unidad = mill ? 'millones' : 'miles';
    const u = t.match(/ultimo a.o\s*:?\s*\$?\s*([\d.,]+)/i); if (u) set('s3.costoAnual', pnum(u[1]), p);
    else if (cs.length >= 12) set('s3.costoAnual', Math.round(D.s3.costo.slice(0, 12).reduce((a, b) => a + b, 0) * (mill ? 1e6 : 1e3) / 1000) * 1000, p, 'suma de 12 meses de la gráfica');
  }
  // Factura
  if (pg.fact) {
    const cand = pg.fact.charts.filter(c => c.series.some(s => /^factura/.test(sq(s.name)))).sort((a, b) => a.series.length - b.series.length)[0];
    if (cand) { const g = re => cand.series.find(s => re.test(sq(s.name))), a = g(/facturaactual|facturasin/), n = 13, L = cand.series.map(s => s.labels).sort((x, y) => y.length - x.length)[0], vals = s => s ? s.values.slice(0, Math.min(n, L.length)).map(n0) : [];
      D.s6 = { meses: L.slice(0, n).map(mesTxt), actual: vals(a), costoESFV: vals(g(/^costoesf/)), futura: vals(g(/facturafutura|facturacon/)), ahorro: vals(g(/^ahorro$/)) }; }
    const nom = sq(pg.fact.items.map(i => i.s).join(' ') + pg.fact.charts.flatMap(c => c.series.map(s => s.name)).join(' '));
    D.operador = /afinia/.test(nom) ? 'Afinia' : /aire/.test(nom) ? 'Air-e' : '';
  }
  // Valor de la planta: tabla de detalle y forma de pago
  if (pg.valor) {
    const p = pg.valor, its = p.items.filter(i => !i.rot), money = i => /\d{1,3}([.,]\d{3})+/.test(i.s);
    // a cada fila (ubicada por sus cifras) se le asignan los renglones de texto más cercanos
    const etiquetas = (ys, x0, x1, y0) => { const out = ys.map(() => []); its.filter(i => cy(i) > y0 && cx(i) > x0 && cx(i) < x1 && /[a-z]{2}/i.test(i.s) && !money(i)).forEach(i => { let k = 0; ys.forEach((y, j) => { if (Math.abs(y - cy(i)) < Math.abs(ys[k] - cy(i))) k = j; }); if (Math.abs(ys[k] - cy(i)) < 0.24) out[k].push(i); }); return out.map(a => limpio(a.sort((m, n) => m.y - n.y || m.x - n.x).map(i => i.s).join(' '))); };
    const filas = (y0, y1, x0, x1) => { const r = []; its.filter(i => money(i) && cy(i) > y0 && cy(i) < y1 && cx(i) > x0 && cx(i) < x1).forEach(i => { const f = r.find(f => Math.abs(f.y - cy(i)) < 0.09); if (f) f.a.push(i); else r.push({ y: cy(i), a: [i] }); }); return r.sort((a, b) => a.y - b.y).map(f => ({ y: f.y, v: f.a.sort((a, b) => a.x - b.x).flatMap(i => (i.s.match(/\d{1,3}(?:[.,]\d{3})+/g) || []).map(pnum)) })); };
    const hA = its.find(i => /^pvantes(de)?iva/.test(sq(i.s))), hB = its.find(i => /pvivaincluido$/.test(sq(i.s)));
    if (hA && hB) {
      const todas = filas(hA.y + hA.h * 0.6, 7.6, hA.x - 0.6, hB.x + hB.w + 0.5), fs = todas.filter(f => f.v.length >= 2), tg = its.find(i => /^totalgeneral/.test(sq(i.s)));
      const yT = tg ? cy(tg) + 0.12 : 99, ok = fs.filter(f => f.y < yT), izq = its.filter(i => Math.abs(cy(i) - cy(hA)) < 0.15 && cx(i) < hA.x)[0];
      const lab = etiquetas(ok.map(f => f.y), izq ? izq.x - 0.8 : 0, hA.x - 0.05, cy(hA) + 0.08);
      ok.forEach((f, i) => { if (/^total/i.test(lab[i])) D.s7.total = f.v.slice(0, 2); else if (lab[i] && !/^(detalle|descripci)/i.test(lab[i])) D.s7.detalle.push([lab[i], f.v[0], f.v[1]]); });
      const cojas = todas.filter(f => f.y < yT - (tg ? 0.24 : 0) && f.v.length < 2).length; if (cojas) avisos.push(`en la tabla de precios hay ${cojas} fila(s) que no pude leer completas; complétalas antes de enviar la cotización`);
      src['s7'] = 1;
    } else { // propuestas «EPC» con un solo valor
      const t = its.map(i => i.s).join(' '), a = t.match(/([\d.,]{7,})\s*(?:\*\s*)?antes de iva/i), b = t.match(/([\d.,]{7,})\s*(?:\*\s*)?(?:con iva|iva incluido)/i);
      if (a && b) { const v = [pnum(a[1]), pnum(b[1])], l = its.find(i => /^valordelproyecto/.test(sq(i.s))); D.s7.total = v; D.s7.detalle = [[l ? l.s : 'Valor del proyecto', ...v]]; src['s7'] = 1; }
    }
    const hP = its.find(i => /^porcentaje$/.test(sq(i.s))) || its.find(i => /^porcentajevalorantes/.test(sq(i.s))), hV = its.find(i => /valorantes(de)?iva/.test(sq(i.s)));
    if (hP && hV) {
      const px = hP === hV ? hP.x : cx(hP), pcs = its.filter(i => /^\d{1,3}\s*%/.test(i.s) && i.y > hP.y && Math.abs((hP === hV ? i.x : cx(i)) - px) < 0.7).sort((a, b) => a.y - b.y).filter(i => pnum(i.s) < 100);
      const lab = etiquetas(pcs.map(cy), hP.x - 3, hP.x - 0.02, cy(hP) + 0.08), fs = filas(hP.y + 0.05, 7.6, hP.x - 0.2, 13.4);
      pcs.forEach((i, k) => { const f = fs.filter(f => Math.abs(f.y - cy(i)) < 0.2).sort((a, b) => Math.abs(a.y - cy(i)) - Math.abs(b.y - cy(i)))[0]; if (!/^total/i.test(lab[k])) D.s7.flujo.push([lab[k] || 'Pago ' + (k + 1), pnum(i.s) / 100, f ? f.v[0] || 0 : 0, f ? f.v[1] || 0 : 0]); });
    }
    // total: el de la tabla; si no se pudo leer, la suma de los pagos; si tampoco, la suma de los ítems
    const s = k => D.s7.detalle.reduce((a, r) => a + r[k], 0), pagos = k => D.s7.flujo.reduce((a, r) => a + r[k], 0);
    if (!D.s7.total[1]) D.s7.total = D.s7.flujo.length && Math.abs(pagos(1) - 1) < 0.005 && D.s7.flujo.every(r => r[2] && r[3]) ? [pagos(2), pagos(3)] : [s(1), s(2)];
    if (Math.abs(s(2) - D.s7.total[1]) > 1000) avisos.push(`los ítems de la tabla suman ${money2(s(2))} con IVA, pero el total es ${money2(D.s7.total[1])}`);
    if (!D.s7.flujo.length) its.forEach(i => { const m = i.s.match(/^(\d{1,3})\s*%\s+(.{4,})/); if (m) D.s7.flujo.push([limpio(m[2]), m[1] / 100, D.s7.total[0] * m[1] / 100, D.s7.total[1] * m[1] / 100]); });
    if (D.s7.flujo.length) {
      const pc = D.s7.flujo.reduce((a, r) => a + r[1], 0), v = D.s7.flujo.reduce((a, r) => a + r[3], 0);
      if (Math.abs(pc - 1) > 0.005) avisos.push(`los porcentajes de la forma de pago suman ${Math.round(pc * 100)} %`);
      else if (v && D.s7.total[1] && Math.abs(v - D.s7.total[1]) > 1000) avisos.push(`los pagos suman ${money2(v)} con IVA, pero el total de la planta es ${money2(D.s7.total[1])}`);
    }
  }
  // Indicadores (capital propio y financiamiento)
  const comparativo = (p, vc) => { const hs = p.items.filter(i => !i.rot && /^\d+\s*a.os$/i.test(i.s)); for (const a of hs) { const b = hs.find(b => b !== a && b.x > a.x && Math.abs(cy(a) - cy(b)) < 0.1); if (!b) continue;
      const row = re => { const l = p.items.find(i => !i.rot && i.y > a.y && i.x < a.x && re.test(sq(i.s))); if (!l) return null; const t = p.items.filter(i => cifra(i) && i !== l && Math.abs(cy(i) - cy(l)) < 0.13 && cx(i) > l.x + 0.3 && cx(i) < b.x + b.w + 0.6).sort((m, n) => m.x - n.x).flatMap(i => (i.s.match(/\d[\d.,]*/g) || []).map(pnum)); return t.length >= 2 ? t.slice(0, 2) : null; };
      const pc = row(/^%ahorro/); vc.actual = row(/^situacionactual/) || [null, null]; vc.esf = row(/^costoesf/) || [null, null]; vc.ahorro = row(/^ahorro$/) || [null, null]; vc.pct = pc ? pc.map(x => x / 100) : [null, null];
      return [a.s, b.s]; } return null; };
  const flujo = (p, o) => { const s = serie(p, /flujoacumulado/); if (s) s.labels.forEach((l, i) => { if (l && s.values[i] != null) { o.anios.push(String(l)); o.acum.push(Math.round(s.values[i])); } }); };
  const comunes = p => {
    const f = (path, re) => { if (get0(D, path) == null) { const i = alLado(p, re); if (i) set(path, pnum(i.s), p); } };
    f('s8.omAnual', /^costosestimadosanuales/); f('s8.om5', /^costosestimadosdeo.men5/);
    f('s8.cuota', /^cuota/); if (!D.s8.condiciones) { const c = alLado(p, /^condiciones/, i => /tasa/i.test(i.s)); if (c) set('s8.condiciones', c.s, p); }
  };
  if (pg.fin) { const c = alLado(pg.fin, /^cuota/); if (c) set('s8.cuota', pnum(c.s), pg.fin); } // aquí va exacta; en capital propio, redondeada
  if (pg.ind) {
    const p = pg.ind; D.s8.cols = comparativo(p, D.s8.vc) || undefined; flujo(p, D.s8); comunes(p);
    const a = alLado(p, /^ahorrosanuales/); if (a) set('s8.ahorroAnual', pnum(a.s), p);
    const l = p.items.find(i => /^ahorrosestimadosen\d+anos/.test(sq(i.s))); if (l) { D.s8.ahorroAnios = +sq(l.s).match(/en(\d+)/)[1]; const b = alLado(p, /^ahorrosestimadosen\d+anos/); if (b) set('s8.ahorro10', pnum(b.s), p, `en ${D.s8.ahorroAnios} años`); }
    const r = alLado(p, /^tiempoderetorno/); if (r) set('s8.retorno', pnum(r.s), p);
  }
  if (pg.fin) { const p = pg.fin; D.fin.cols = comparativo(p, D.fin.vc) || undefined; flujo(p, D.fin); comunes(p);
    const om = alLado(p, /^costosestimadosanuales/), v = om && pnum(om.s); if (v && D.s8.omAnual && Math.abs(v - D.s8.omAnual) > 1000) avisos.push(`el O&M anual es ${money2(D.s8.omAnual)} en capital propio y ${money2(v)} en financiamiento; se usa el primero en las dos`);
    const a = alLado(p, /^ahorrosestimadosen5anos/); if (a) set('fin.ahorro5', pnum(a.s), p); if (D.fin.ahorro5 == null && D.fin.vc.ahorro[0]) set('fin.ahorro5', D.fin.vc.ahorro[0], p); }
  // Beneficios tributarios: los tres valores en orden, y el trámite UPME de la izquierda
  if (pg.ben) {
    const p = pg.ben, v = p.items.filter(i => !i.rot && i.x > 3.3 && /\d{1,3}([.,]\d{3})+/.test(i.s)).map(i => pnum(i.s.match(/\d{1,3}(?:[.,]\d{3})+/)[0]));
    if (v.length >= 3) { set('s9.iva', v[0], p); set('s9.renta', v[1], p); set('s9.dep', v[2], p); }
    const t = limpio(p.items.filter(i => !i.rot && i.x < 3.3 && i.y > 3).map(i => i.s).join(' ')), m = t.match(/\$\s*[\d.,]*\d/);
    if (m) set('s9.upme', (m[0].replace(/\s/g, '') + ' ' + limpio(t.slice(m.index + m[0].length).replace(/[()]/g, ' ')).replace(/^No /, 'no ')).trim(), p); else if (/incluido/i.test(t)) set('s9.upme', 'incluido en el proyecto', p);
    if (D.s7.total[0] && D.s9.renta && Math.abs(D.s9.renta * 2 / D.s7.total[0] - 1) > 0.005) avisos.push(`el descuento en renta (${money2(D.s9.renta)}) no es el 50 % del valor antes de IVA (${money2(D.s7.total[0] / 2)})`);
  }
  // Gráficas: datos guardados en el PDF, o recorte de la gráfica original cuando el PDF no trae sus datos
  if (doc.charts) for (const k of ['s3', 's5', 's6', 's8', 'fin']) Object.assign(D[k], doc.charts[k] || {});
  if (esPdf) {
    const plantilla = { s3: [0.9, 1.5, 10.8, 4], s5: [6.89, 2.15, 6.07, 3.07], s6: [1.2, 1.7, 10.9, 4.6], s8: [8.4, 2.6, 4.8, 2.75], fin: [5.03, 3.46, 7.81, 3.26] };
    const caja = (p, f, px = 0.2, py = 0.12) => { const a = p.items.filter(f); if (a.length < 6) return null; const x0 = Math.min(...a.map(i => i.x)) - px, y0 = Math.min(...a.map(i => i.y)) - py, x1 = Math.max(...a.map(i => i.x + i.w)) + px, y1 = Math.max(...a.map(i => i.y + i.h)) + py; return { x: Math.max(0, x0), y: y0, w: x1 - x0, h: y1 - y0 }; };
    const eje = i => /^\$?\s*-?\s*[\d.,]*$/.test(i.s) || MES_RE.test(i.s) || /^[\d\s]+$/.test(i.s);
    const flujoBox = p => { const ys = p.items.filter(i => /^20[2-6]\d/.test(i.s) && i.x > 4.5); if (ys.length < 5) return null; const x0 = Math.min(...ys.map(i => i.x)) - 0.75, yA = Math.min(...p.items.filter(i => /flujoa/.test(sq(i.s))).map(i => i.y), 9);
      return caja(p, i => i.x > x0 && i.y > (yA < 9 ? yA + 0.2 : 2) && (ys.includes(i) || (/^-?\d{1,4}$/.test(i.s))), 0.12); };
    const def = {
      s3: [pg.ener, !D.s3.consumo.length, p => caja(p, i => i.y > 1 && (eje(i) || /^(costodelaenergia|costoenergia$|consumoactual)/.test(sq(i.s))))],
      s5: [pg.size, !D.s5.horaProd.length, p => caja(p, i => i.x > 5.7 && i.y > 1.5 && (eje(i) || /funcionamiento|consumohorario|produccionhoraria|kwh.?mes|^\(\d+%\)|energiaimportada|^excedentes|^autoconsum/.test(sq(i.s))) && !/cubrimiento|anual/i.test(i.s))],
      s6: [pg.fact, !D.s6.actual.length, p => caja(p, i => i.y > 1.6 && (eje(i) || /^(comparativo|facturaactual|facturafutura|facturasin|facturacon|costoesfv|ahorro$|prestamo)/.test(sq(i.s))))],
      s8: [pg.ind, !D.s8.acum.length, flujoBox], fin: [pg.fin, !D.fin.acum.length, flujoBox],
    };
    for (const k in def) { const [p, falta, f] = def[k]; if (!p || !falta) continue; let b = p.raster ? null : f(p); if (!b && p.raster) { const t = plantilla[k]; b = { x: t[0], y: t[1], w: t[2], h: t[3] }; } if (b && b.w > 1 && b.h > 0.8) D.img[k] = await doc.caja(p.n, b); }
  }
  // Fotos del área y captura del transformador (sin logos ni adornos)
  const fotosDe = async p => { if (!p) return []; const out = [];
    if (p.raster) { if (!/(pega|clic)aqui/.test(p.t)) { const f = await doc.caja(p.n, p === pg.tr ? { x: 0.6, y: 2.35, w: 9.3, h: 4.75 } : { x: 0.6, y: 2.95, w: 9.6, h: 4.1 }); out.push(f); } return out; }
    for (const q of p.pics) if (q.w > 1.2 && q.h > 0.9 && q.w * q.h > 2 && q.w * q.h < 85) { const f = await doc.foto(q, p.n); if (f) out.push(f); } return out; };
  const ubic = find(p => /ubicaciondepaneles/.test(p.t));
  const fotos = [...await fotosDe(pg.area), ...(ubic && ubic !== pg.area ? await fotosDe(ubic) : [])], fotoTR = pg.tr && pg.tr !== pg.area ? (await fotosDe(pg.tr))[0] || null : null;
  E.oferta = ofertaDePropuesta(D, E);
  const falta = []; const f = (c, t) => { if (!c) falta.push(t); };
  f(D.s5.np, 'número de paneles'); f(D.s5.inversor, 'inversores'); f(D.s5.potencia, 'potencia'); f(D.s5.produccion, 'producción'); f(D.s5.consumo, 'consumo'); f(D.s7.detalle.length, 'valor de la planta'); f(D.s7.flujo.length, 'forma de pago');
  f(pg.ener, 'costo de energía tradicional'); f(D.s4.areaReq, 'área requerida'); f(pg.fact, 'comparativo de la factura'); f(D.s8.ahorroAnual, 'indicadores económicos'); f(D.s9.iva, 'beneficios tributarios');
  if (pg.ind) f(D.s8.vc.actual[0], 'comparativo a 5 y 20 años de capital propio'); if (pg.fin) f(D.fin.vc.actual[0], 'comparativo a 5 y 20 años de financiamiento');
  return { D, E, portada, fotos, fotoTR, falta, avisos, ocr: !!doc.ocr, hay: { ener: !!pg.ener, area: !!pg.area, tr: !!pg.tr, size: !!pg.size, fact: !!pg.fact, valor: !!pg.valor, ind: !!pg.ind, fin: !!pg.fin, ben: !!pg.ben } };
}
const get0 = (o, p) => p.split('.').reduce((a, k) => a && a[k], o);
const money2 = x => '$' + fmt(x);

/* Oferta de la cotización a partir de la tabla de la propuesta. La propuesta no separa paneles de inversor ni
   trae el desglose de administración, imprevistos y utilidad, así que esos ítems van en una sola línea. */
function ofertaDePropuesta(D, E) {
  if (!D.s7.detalle.length) return null;
  const rows = D.s7.detalle.map(r => ({ t: norm(r[0]), label: r[0], a: r[1], e: r[2] })), items = [], q = E.panel ? E.panel.q : 1;
  const take = re => { const r = rows.filter(x => !x.used && re.test(x.t)); r.forEach(x => { x.used = 1; }); return r; };
  const add = (desc, r, qty = 1) => { if (r.length) items.push({ desc, qty, a: r.reduce((s, x) => s + x.a, 0), e: r.reduce((s, x) => s + x.e, 0) }); };
  add('SUMINISTRO DE EQUIPOS DE ENERGIA RENOVABLE (PANELES E INVERSORES)', take(/equipos de energ/));
  add('SUMINISTRO DE EQUIPOS DE ALMACENAMIENTO', take(/equipos de almacenamiento|^bater/));
  add('SUMINISTRO DE MATERIALES Y/O EQUIPOS', take(/materiales|medidor/)); add('ESTRUCTURA METALICA', take(/estructura/), q); add('DISEÑO E INGENIERIA', take(/dise/));
  add('SERVICIO DE INSTALACION', take(/instalaci/)); add('CERTIFICACION RETIE', take(/retie/)); add('TRÁMITE ANTE OR', take(/tramite/));
  rows.filter(x => !x.used).forEach(x => add(x.label.toUpperCase(), [x]));
  // cuadre con el total de la propuesta, en el primer ítem (mismo criterio que con el Excel: hasta 3 %)
  const dif = D.s7.total[1] - items.reduce((s, x) => s + x.e, 0); if (dif && Math.abs(dif) <= D.s7.total[1] * 0.03) { items[0].e += dif; items[0].a += dif; }
  const total = items.reduce((s, x) => s + x.e, 0), iva = items.reduce((s, x) => s + x.e - x.a, 0);
  return { items, total, iva, bruto: total - iva, ajuste: 0, totalSigo: total };
}

/* Datos de las gráficas para guardar dentro del PDF que descarga esta página (así se vuelve a leer completo) */
function marcaPdf(D) {
  const r = a => (a || []).map(v => typeof v === 'number' ? Math.round(v * 1000) / 1000 : v);
  const o = { s3: { meses: D.s3.meses, costo: r(D.s3.costo), consumo: r(D.s3.consumo), unidad: D.s3.unidad }, s5: { horaConsumo: r(D.s5.horaConsumo), horaProd: r(D.s5.horaProd) }, s6: { meses: D.s6.meses, actual: r(D.s6.actual), costoESFV: r(D.s6.costoESFV), futura: r(D.s6.futura), ahorro: r(D.s6.ahorro) }, s8: { anios: D.s8.anios, acum: D.s8.acum }, fin: { anios: D.fin.anios, acum: D.fin.acum } };
  for (const k in D.img || {}) delete o[k];
  return PROP_MARCA + JSON.stringify(o).replace(/[^\x20-\x7e]/g, c => '\\u' + c.charCodeAt(0).toString(16).padStart(4, '0'));
}
/* Capa de texto invisible: el PDF se ve igual, pero se puede buscar, copiar y volver a leer */
function capaTexto(doc, root) {
  const o = root.getBoundingClientRect(), w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT), g = document.createRange();
  doc.setFont('helvetica', 'normal');
  for (let n; (n = w.nextNode());) {
    if (!n.nodeValue.trim() || n.parentElement.closest('svg,.x,.h')) continue;
    const ls = []; for (const m of n.nodeValue.matchAll(/\S+/g)) { g.setStart(n, m.index); g.setEnd(n, m.index + m[0].length); const r = g.getBoundingClientRect(), l = ls.at(-1); if (l && Math.abs(l.b - r.bottom) < 3) { l.s += ' ' + m[0]; l.r = r.right; } else ls.push({ s: m[0], l: r.left, r: r.right, t: r.top, b: r.bottom }); }
    ls.forEach(l => { const s = l.s.replace(/[“”]/g, '"').replace(/[–—]/g, '-').replace(/[^\x20-\xff]/g, ''); if (!s.trim()) return; doc.setFontSize(10); const k = doc.getTextWidth(s); if (!k) return; doc.setFontSize(Math.max(1, 10 * (l.r - l.l) / k)); doc.text(s, l.l - o.left, l.b - o.top - (l.b - l.t) * 0.22, { renderingMode: 'invisible' }); });
  }
}
