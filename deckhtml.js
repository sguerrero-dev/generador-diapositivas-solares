/* Dibuja en HTML editable las mismas diapositivas que build() arma para PowerPoint.
   Imita la parte de la API de PptxGenJS que usa core.js: addSlide, addText, addShape,
   addImage, addTable y addChart. 1 pulgada = 96 px; la diapositiva mide 1280 × 720. */
const PX = 96, PT = 96 / 72;
const FONTMAP = { Calibri: "Calibri, Carlito, Inter, system-ui, sans-serif", Montserrat: "Montserrat, Inter, sans-serif", Rockwell: "Rockwell, 'Roboto Slab', Georgia, serif", Cambria: "Cambria, Georgia, serif" };
const ff = f => FONTMAP[f] || (f ? f + ', Inter, sans-serif' : 'Inter, sans-serif');
const hex = c => (c ? '#' + c : 'transparent');
const el = (tag, css, parent) => { const e = document.createElement(tag); if (css) e.style.cssText = css; if (parent) parent.appendChild(e); return e; };
const box = o => `position:absolute;left:${(o.x || 0) * PX}px;top:${(o.y || 0) * PX}px;width:${(o.w || 0) * PX}px;height:${(o.h || 0) * PX}px;`;
const marg = m => { if (m == null) return [0.05, 0.1, 0.05, 0.1]; if (Array.isArray(m)) return m; return [m, m, m, m].map(x => x / 72); };

class HtmlSlide {
  constructor(root) { this.root = root; this._bg = '#fff'; this.items = []; }
  set background(b) { if (b && b.color) this.root.style.background = hex(b.color); }
  get background() { return null; }

  addShape(type, o) {
    const fill = o.fill && o.fill.color ? (o.fill.transparency ? hex(o.fill.color) + Math.round((100 - o.fill.transparency) * 2.55).toString(16).padStart(2, '0') : hex(o.fill.color)) : 'transparent';
    const ln = o.line || null;
    if (type === 'line') {
      const w = (ln && ln.width ? ln.width : 1) * PT, st = ln && ln.dashType ? 'dashed' : 'solid', c = hex(ln && ln.color);
      el('div', box(o) + (o.h ? `border-left:${w}px ${st} ${c};` : `height:0;border-top:${w}px ${st} ${c};`), this.root);
      return;
    }
    const border = ln && ln.color ? `border:${(ln.width || 0.75) * PT}px ${ln.dashType ? 'dashed' : 'solid'} ${hex(ln.color)};` : '';
    if (type === 'wave') {
      const W = o.w * PX, H = o.h * PX;
      const d = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
      d.setAttribute('viewBox', `0 0 ${W} ${H}`); d.setAttribute('style', box(o));
      d.innerHTML = `<path d="M0 0H${W}V${H * 0.55}C${W * 0.75} ${H * 0.05} ${W * 0.3} ${H * 1.05} 0 ${H * 0.75}Z" fill="${fill}"/>`;
      this.root.appendChild(d); return;
    }
    const rad = type === 'roundRect' ? `border-radius:${(o.rectRadius || 0.1) * PX}px;` : type === 'ellipse' ? 'border-radius:50%;' : '';
    el('div', box(o) + `background:${fill};box-sizing:border-box;${border}${rad}`, this.root);
  }

  addImage(o) {
    // Caja movible y redimensionable: la imagen la llena y el asa de la esquina cambia el tamaño.
    const b = el('div', box(o) + 'touch-action:none;', this.root); b.className = 'mv';
    const i = el('img', `display:block;width:100%;height:100%;object-fit:fill;pointer-events:none;${o.transparency ? 'opacity:' + (1 - o.transparency / 100) + ';' : ''}`, b);
    i.src = o.data.startsWith('data:') ? o.data : 'data:' + o.data; i.alt = ''; i.draggable = false;
    el('div', '', b).className = 'h';
    const x = el('div', '', b); x.className = 'x'; x.title = 'Quitar esta imagen'; x.textContent = '×';
    this.items.push({ k: 'img', el: b });
  }

  _runs(t, o, e) {
    const base = o.fontSize || 18;
    const runs = typeof t === 'string' ? [{ text: t, options: {} }] : t;
    const anyBullet = runs.some(r => r.options && r.options.bullet);
    let p = null;
    const newP = bullet => { p = el(anyBullet ? 'li' : 'div', `margin:0 0 ${(o.paraSpaceAfter || 0) * PT}px 0;${anyBullet && !bullet ? 'list-style:none;' : ''}`, e); };
    if (!anyBullet) newP(false);
    runs.forEach(r => {
      const ro = r.options || {};
      if (anyBullet) newP(ro.bullet);
      const parts = String(r.text).split('\n');
      parts.forEach((part, i) => {
        if (i) { if (anyBullet) p.appendChild(document.createElement('br')); else newP(false); }
        const s = el('span', `${ro.bold ? 'font-weight:700;' : ''}${ro.italic ? 'font-style:italic;' : ''}${ro.color ? 'color:' + hex(ro.color) + ';' : ''}${ro.fontSize ? 'font-size:' + ro.fontSize * PT + 'px;' : ''}`, p);
        s.textContent = part;
      });
      if (ro.breakLine && !anyBullet) newP(false);
    });
    return base;
  }

  addText(t, o) {
    const m = marg(o.margin);
    const outer = el('div', box(o) + `display:flex;flex-direction:column;justify-content:${o.valign === 'middle' ? 'center' : o.valign === 'bottom' ? 'flex-end' : 'flex-start'};padding:${m[0] * PX}px ${m[1] * PX}px ${m[2] * PX}px ${m[3] * PX}px;box-sizing:border-box;overflow:visible;`, this.root);
    const lh = o.lineSpacingMultiple ? 1.2 * o.lineSpacingMultiple : 1.2;
    const anyBullet = typeof t !== 'string' && t.some(r => r.options && r.options.bullet);
    const e = el(anyBullet ? 'ul' : 'div', `margin:0;${anyBullet ? 'padding-left:1.2em;' : 'padding:0;'}font-family:${ff(o.fontFace)};font-size:${(o.fontSize || 18) * PT}px;line-height:${lh};color:${hex(o.color || '000000')};text-align:${o.align || 'left'};${o.bold ? 'font-weight:700;' : ''}${o.italic ? 'font-style:italic;' : ''}${o.charSpacing ? 'letter-spacing:' + o.charSpacing * PT + 'px;' : ''}${o.transparency ? 'opacity:0;' : ''}`, outer);
    if (o.ph) {
      // Recuadro vacío de foto: en la vista previa, un clic abre el selector de imagen
      outer.className = 'ph'; outer.dataset.ph = o.ph;
      e.textContent = o.ph === 'tr' ? 'Haz clic aquí para cargar la captura del transformador' : 'Haz clic aquí para cargar la foto del área';
      el('div', 'font-size:0.8em;margin-top:6px', e).textContent = 'Luego podrás moverla y cambiarle el tamaño';
      this.items.push({ k: 'ph' });
      return;
    }
    e.className = 'ed'; e.contentEditable = 'true'; e.spellcheck = false;
    this._runs(t, o, e);
    this.items.push({ k: 'text', el: e, orig: e.innerHTML });
  }

  addTable(rows, o) {
    const tb = el('table', `position:absolute;left:${o.x * PX}px;top:${o.y * PX}px;width:${o.w * PX}px;border-collapse:collapse;table-layout:fixed;font-family:${ff(o.fontFace)};font-size:${(o.fontSize || 10) * PT}px;color:${hex(o.color || '000000')};`, this.root);
    const cg = el('colgroup', '', tb); (o.colW || []).forEach(w => el('col', `width:${w * PX}px`, cg));
    const m = marg(o.margin);
    const bd = b => (b && b.type !== 'none' && b.color ? `${(b.pt || 0.75) * PT}px solid ${hex(b.color)}` : 'none');
    rows.forEach(r => {
      const tr = el('tr', `height:${(o.rowH || 0.25) * PX}px`, tb);
      r.forEach(c => {
        const co = typeof c === 'object' && c ? c.options || {} : {};
        const td = el('td', `padding:${m[0] * PX}px ${m[1] * PX}px ${m[2] * PX}px ${m[3] * PX}px;vertical-align:${(co.valign || o.valign) === 'middle' ? 'middle' : 'middle'};text-align:${co.align || 'left'};border:${bd(co.border || o.border)};${co.fill && co.fill.color ? 'background:' + hex(co.fill.color) + ';' : ''}${co.color ? 'color:' + hex(co.color) + ';' : ''}${co.bold ? 'font-weight:700;' : ''}overflow:hidden;line-height:1.15;`, tr);
        if (co.colspan) td.colSpan = co.colspan;
        td.textContent = typeof c === 'object' && c ? c.text : String(c);
        td.className = 'ed'; td.contentEditable = 'true'; td.spellcheck = false;
      });
    });
    this.items.push({ k: 'table', el: tb, orig: [...tb.rows].map(tr => [...tr.cells].map(td => td.textContent)) });
  }

  addChart(a, b, c) {
    let parts, o;
    if (Array.isArray(a)) { parts = a; o = b; } else { parts = [{ type: a, data: b, options: c }]; o = c; }
    const W = o.w * PX, H = o.h * PX;
    const svg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
    svg.setAttribute('viewBox', `0 0 ${W} ${H}`); svg.setAttribute('style', box(o) + 'overflow:visible');
    svg.innerHTML = chartSVG(parts, o, W, H);
    this.root.appendChild(svg);
  }
}

function numFmt(code, v) {
  code = code || '#,##0';
  const dec = ((code.split('.')[1] || '').match(/0/g) || []).length;
  const s = new Intl.NumberFormat('es-CO', { minimumFractionDigits: dec, maximumFractionDigits: dec, useGrouping: code.includes(',') }).format(v);
  return (code.includes('$') ? '$ ' : '') + s;
}
function niceScale(min, max, n = 7) {
  if (min === max) max = min + 1;
  const raw = (max - min) / n, mag = Math.pow(10, Math.floor(Math.log10(raw)));
  const step = [1, 2, 2.5, 5, 10].map(k => k * mag).find(s => s >= raw);
  return { lo: Math.floor(min / step) * step, hi: Math.ceil(max / step) * step, step };
}
const xs = s => String(s).replace(/[&<>"]/g, ch => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[ch]));

function chartSVG(parts, o, W, H) {
  const F = 'font-family="Calibri, Carlito, Inter, sans-serif"';
  const fs = k => (o[k] || 9) * PT;
  let out = '';
  if (o.plotArea && o.plotArea.fill) out += `<rect width="${W}" height="${H}" fill="${hex(o.plotArea.fill.color)}"/>`;
  let top = 6;
  if (o.showTitle) { out += `<text x="${W / 2}" y="${fs('titleFontSize') + 4}" text-anchor="middle" font-size="${fs('titleFontSize')}" fill="${hex(o.titleColor || '595959')}" ${o.titleBold ? 'font-weight="700"' : ''} ${F}>${xs(o.title)}</text>`; top = fs('titleFontSize') + 14; }
  const series = [];
  parts.forEach(p => { const po = p.options || {}; const cols = po.chartColors || o.chartColors || []; p.data.forEach((d, i) => series.push({ type: p.type, d, color: cols[i % cols.length] || '31674A', po })); });
  const labels = series[0].d.labels;
  const rot = o.catAxisLabelRotate === -90;
  const legendH = o.showLegend ? 20 : 0;
  const catH = rot || (o.catAxisLabelRotate == null && labels.length > 14) ? 34 : 16;
  const sec = s => !!(s.po && s.po.secondaryValAxis);
  const all = series.filter(s => !sec(s)).flatMap(s => s.d.values), all2 = series.filter(sec).flatMap(s => s.d.values);
  const sc = niceScale(Math.min(0, ...all), Math.max(0, ...all));
  const sc2 = all2.length ? niceScale(Math.min(0, ...all2), Math.max(0, ...all2)) : null;
  const va = o.valAxes || [];
  const fmt1 = (va[0] && va[0].valAxisLabelFormatCode) || o.valAxisLabelFormatCode, fmt2 = (va[1] && va[1].valAxisLabelFormatCode) || '#,##0';
  const left = 56, right = sc2 ? 56 : 10, bottom = legendH + catH + 4;
  const pw = W - left - right, ph = H - top - bottom;
  const y = v => top + ph - (v - sc.lo) / (sc.hi - sc.lo) * ph;
  const y2 = v => top + ph - (v - sc2.lo) / (sc2.hi - sc2.lo) * ph;
  const yOf = s => (sec(s) ? y2 : y);
  const n = labels.length, cw = pw / n, cx = i => left + cw * (i + 0.5);
  // eje y
  const vfs = (va[0] && va[0].valAxisLabelFontSize ? va[0].valAxisLabelFontSize * PT : fs('valAxisLabelFontSize'));
  for (let v = sc.lo; v <= sc.hi + 1e-9; v += sc.step) out += `<text x="${left - 5}" y="${y(v) + 3}" text-anchor="end" font-size="${vfs}" fill="#595959" ${F}>${xs(numFmt(fmt1, v))}</text>`;
  if (sc2) for (let v = sc2.lo; v <= sc2.hi + 1e-9; v += sc2.step) out += `<text x="${left + pw + 5}" y="${y2(v) + 3}" text-anchor="start" font-size="${vfs}" fill="#595959" ${F}>${xs(numFmt(fmt2, v))}</text>`;
  out += `<line x1="${left}" y1="${top}" x2="${left}" y2="${top + ph}" stroke="#bfbfbf"/><line x1="${left}" y1="${y(0)}" x2="${left + pw}" y2="${y(0)}" stroke="#bfbfbf"/>`;
  // categorías
  labels.forEach((l, i) => {
    const yy = top + ph + 4;
    out += rot ? `<text transform="translate(${cx(i) + 3},${yy}) rotate(-90)" text-anchor="end" font-size="${fs('catAxisLabelFontSize')}" fill="#595959" ${F}>${xs(l)}</text>`
      : `<text x="${cx(i)}" y="${yy + fs('catAxisLabelFontSize')}" text-anchor="middle" font-size="${fs('catAxisLabelFontSize')}" fill="#595959" ${F}>${xs(l)}</text>`;
  });
  // áreas
  series.filter(s => s.type === 'area').forEach(s => {
    const pts = s.d.values.map((v, i) => `${cx(i)},${y(v)}`).join(' ');
    out += `<polygon points="${cx(0)},${y(0)} ${pts} ${cx(n - 1)},${y(0)}" fill="${hex(s.color)}" fill-opacity="${(o.chartColorsOpacity || 100) / 100}"/>`;
  });
  // barras
  const bars = series.filter(s => s.type === 'bar');
  if (bars.length) {
    const gap = (bars[0].po.barGapWidthPct ?? o.barGapWidthPct ?? 100) / 100;
    const bw = cw / (bars.length + gap);
    bars.forEach((s, k) => s.d.values.forEach((v, i) => {
      const x0 = left + cw * i + (cw - bw * bars.length) / 2 + bw * k, y0 = y(Math.max(v, 0)), hh = Math.abs(y(v) - y(0));
      out += `<rect x="${x0}" y="${y0}" width="${bw * 0.98}" height="${hh}" fill="${hex(s.color)}"/>`;
      if (s.po.showValue || o.showValue) {
        const fz = (s.po.dataLabelFontSize || o.dataLabelFontSize || 8) * PT;
        out += `<text x="${x0 + bw / 2}" y="${v >= 0 ? y0 - 3 : y(v) + fz + 2}" text-anchor="middle" font-size="${fz}" fill="#404040" ${F}>${xs(numFmt(s.po.dataLabelFormatCode || o.dataLabelFormatCode, v))}</text>`;
      }
    }));
  }
  // líneas
  series.filter(s => s.type === 'line').forEach(s => {
    out += `<polyline points="${s.d.values.map((v, i) => `${cx(i)},${yOf(s)(v)}`).join(' ')}" fill="none" stroke="${hex(s.color)}" stroke-width="${(s.po.lineSize || 2) * PT}"/>`;
    if (s.po.labelLast && n) { // valor escrito en el último punto (p. ej. promedios)
      const v = s.d.values[n - 1], px = cx(n - 1), py = yOf(s)(v), fz = (s.po.dataLabelFontSize || 9) * PT;
      out += `<circle cx="${px}" cy="${py}" r="3.5" fill="${hex(s.color)}"/><text x="${px}" y="${py - 6}" text-anchor="middle" font-size="${fz}" font-weight="700" fill="${hex(s.color)}" ${F}>${xs(numFmt(s.po.dataLabelFormatCode || '0.000', v))}</text>`;
    }
  });
  // leyenda
  if (o.showLegend) {
    const lf = fs('legendFontSize'); let tw = 0;
    const items = series.map(s => { const w = 14 + String(s.d.name).length * lf * 0.52 + 14; tw += w; return [s, w]; });
    let lx = (W - tw) / 2; const ly = H - 8;
    items.forEach(([s, w]) => {
      out += s.type === 'line' ? `<line x1="${lx}" y1="${ly - lf / 3}" x2="${lx + 12}" y2="${ly - lf / 3}" stroke="${hex(s.color)}" stroke-width="2"/>` : `<rect x="${lx}" y="${ly - lf * 0.7}" width="10" height="${lf * 0.7}" fill="${hex(s.color)}"/>`;
      out += `<text x="${lx + 15}" y="${ly}" font-size="${lf}" fill="#404040" ${F}>${xs(s.d.name)}</text>`; lx += w;
    });
  }
  return out;
}

class HtmlDeck {
  constructor(container) { this.container = container; this.slides = []; this.hs = []; }
  addSlide() {
    const wrap = el('div', '', this.container); wrap.className = 'slidewrap';
    const root = el('div', 'position:relative;width:1280px;height:720px;overflow:hidden;background:#fff;', wrap); root.className = 'slide';
    this.slides.push(root);
    const hs = new HtmlSlide(root); this.hs.push(hs);
    return hs;
  }
}

/* PowerPoint con lo editado en la vista previa: build() se vuelve a ejecutar sobre PptxGenJS y, elemento por
   elemento (en el mismo orden), se toma el texto editado, las celdas cambiadas y la posición/tamaño de las fotos. */
const rgbHex = c => { const m = String(c || '').match(/\d+/g); return m && m.length >= 3 ? m.slice(0, 3).map(x => (+x).toString(16).padStart(2, '0')).join('').toUpperCase() : null; };
function runsFromEl(root) {
  const out = [];
  const isBlock = n => n.nodeType === 1 && /^(DIV|LI|P)$/.test(n.tagName);
  const blocks = []; let loose = [];
  root.childNodes.forEach(n => { if (isBlock(n)) { if (loose.length) { blocks.push({ nodes: loose, li: false }); loose = []; } blocks.push({ nodes: [n], li: n.tagName === 'LI', liEl: n }); } else loose.push(n); });
  if (loose.length) blocks.push({ nodes: loose, li: false });
  blocks.forEach((b, bi) => {
    const segs = [];
    const walk = (n, st) => {
      if (n.nodeType === 3) { if (n.nodeValue) segs.push({ text: n.nodeValue, st }); return; }
      if (n.nodeType !== 1) return;
      if (n.tagName === 'BR') { segs.push({ text: '\n', st }); return; }
      const cs = n.style, ns = Object.assign({}, st);
      if (/^(B|STRONG)$/.test(n.tagName) || /bold|[6-9]00/.test(cs.fontWeight || '')) ns.bold = true;
      if (n.tagName === 'I' || cs.fontStyle === 'italic') ns.italic = true;
      if (cs.color) { const h = rgbHex(cs.color); if (h) ns.color = h; }
      if (cs.fontSize && /px$/.test(cs.fontSize)) ns.fontSize = Math.round(parseFloat(cs.fontSize) / PT * 2) / 2;
      n.childNodes.forEach(c => walk(c, ns));
    };
    b.nodes.forEach(n => walk(n, {}));
    while (segs.length && segs[segs.length - 1].text === '\n') segs.pop();
    if (!segs.length) segs.push({ text: '', st: {} });
    segs.forEach((g, i) => {
      const o = Object.assign({}, g.st);
      if (i === 0 && b.li) o.bullet = b.liEl.style.listStyle === 'none' ? false : true;
      if (i === segs.length - 1 && bi < blocks.length - 1) o.breakLine = true;
      out.push({ text: g.text, options: o });
    });
  });
  return out;
}
class EditedPptx {
  constructor(real, hdeck, skip) {
    this.real = real; this.h = hdeck; this.n = 0; this.skip = skip || new Set();
    return new Proxy(this, {
      get: (t, p) => (p in t ? t[p] : (typeof t.real[p] === 'function' ? t.real[p].bind(t.real) : t.real[p])),
      set: (t, p, v) => { if (p in t) t[p] = v; else t.real[p] = v; return true; },
    });
  }
  addSlide() {
    if (this.skip.has(this.n)) { this.n++; const no = () => {}; return { addShape: no, addChart: no, addNotes: no, addText: no, addTable: no, addImage: no, background: null }; } // eliminada
    const s = this.real.addSlide(), hs = this.h && this.h.hs[this.n++];
    let i = 0, ok = !!hs;
    const next = k => { if (!ok) return null; const it = hs.items[i++]; if (!it || it.k !== k) { ok = false; return null; } return it; };
    return {
      set background(v) { s.background = v; }, get background() { return s.background; },
      addShape: (...a) => s.addShape(...a),
      addChart: (...a) => s.addChart(...a),
      addNotes: (...a) => s.addNotes(...a),
      addText: (t, o) => {
        const it = next(o && o.ph ? 'ph' : 'text');
        if (it && it.k === 'text' && it.el.innerHTML !== it.orig) t = runsFromEl(it.el);
        return s.addText(t, o);
      },
      addTable: (rows, o) => {
        const it = next('table');
        if (it) rows = rows.map((r, ri) => r.map((c, ci) => {
          const td = it.el.rows[ri] && it.el.rows[ri].cells[ci]; if (!td) return c;
          const v = td.textContent; if (v === (it.orig[ri] || [])[ci]) return c;
          return typeof c === 'object' && c ? Object.assign({}, c, { text: v }) : v;
        }));
        return s.addTable(rows, o);
      },
      addImage: o => {
        const it = next('img');
        if (it && it.el.dataset.del) return; // quitada en la vista previa
        if (it) { const st = it.el.style, px = v => parseFloat(v) / PX; o = Object.assign({}, o, { x: px(st.left), y: px(st.top), w: px(st.width), h: px(st.height) }); delete o.sizing; }
        return s.addImage(o);
      },
    };
  }
}

/* PowerPoint no permite, con PptxGenJS, etiquetar solo el último punto de una serie. Se ajusta el .pptx ya armado:
   en las series de línea llamadas «Promedio …» se deja un punto y la etiqueta con el valor solo en el último mes. */
async function pptxEtiquetaUltimo(blob, re = /^Promedio /) {
  if (typeof JSZip === 'undefined') return blob;
  const zip = await JSZip.loadAsync(blob);
  const charts = Object.keys(zip.files).filter(f => /^ppt\/charts\/chart\d+\.xml$/.test(f));
  let cambios = 0;
  for (const f of charts) {
    let x = await zip.file(f).async('string');
    if (!/<c:v>Promedio /.test(x)) continue;
    x = x.replace(/<c:ser>[\s\S]*?<\/c:ser>/g, ser => {
      const nm = (ser.match(/<c:tx>[\s\S]*?<c:v>([^<]*)<\/c:v>/) || [])[1] || '';
      if (!re.test(nm) || !/<c:lineChart|<c:marker>/.test(ser)) return ser;
      const n = +((ser.match(/<c:val>[\s\S]*?<c:ptCount val="(\d+)"/) || [])[1] || 0); if (!n) return ser;
      const col = (ser.match(/<a:srgbClr val="([0-9A-Fa-f]{6})"/) || [])[1] || '262626';
      const fill = `<c:spPr><a:solidFill><a:srgbClr val="${col}"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="${col}"/></a:solidFill></a:ln></c:spPr>`;
      const dPt = `<c:dPt><c:idx val="${n - 1}"/><c:marker><c:symbol val="circle"/><c:size val="6"/>${fill}</c:marker><c:bubble3D val="0"/></c:dPt>`;
      const off = '<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>';
      const dLbls = `<c:dLbls><c:dLbl><c:idx val="${n - 1}"/><c:numFmt formatCode="#,##0.000" sourceLinked="0"/><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>` +
        `<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900" b="1"><a:solidFill><a:srgbClr val="${col}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="es-CO"/></a:p></c:txPr>` +
        `<c:dLblPos val="t"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbl>${off}</c:dLbls>`;
      cambios++;
      return ser.replace(/<c:invertIfNegative val="\d"\/>/, '').replace(/<c:dLbls>[\s\S]*?<\/c:dLbls>/, '').replace(/(<\/c:marker>)/, `$1${dPt}${dLbls}`);
    });
    zip.file(f, x);
  }
  return cambios ? zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }) : blob;
}
