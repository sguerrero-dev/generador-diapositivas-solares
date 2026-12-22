/* Cotización Salva Energy: documento de 3 páginas tamaño carta, editable en la página.
   Los datos en negrilla salen del Excel (objeto D de core.js) o de los campos del formulario; el resto es texto fijo. */
const QMESES = ['enero', 'febrero', 'marzo', 'abril', 'mayo', 'junio', 'julio', 'agosto', 'septiembre', 'octubre', 'noviembre', 'diciembre'];
const qesc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const qnum = (x, d = 2) => (x == null || !isFinite(x) ? '' : new Intl.NumberFormat('es-CO', { minimumFractionDigits: d, maximumFractionDigits: d }).format(x));
const qcap = s => s.charAt(0).toUpperCase() + s.slice(1);

// Datos de equipos para la cotización (paneles e inversores de «Equipos principales»)
function quoteEquipos(wb) {
  const R = makeReader(wb), out = { panel: null, inversores: [] };
  for (let r = 9; r <= 20; r++) {
    const d = String(R.v('Capex completo', 'B' + r) || ''), q = R.num('Capex completo', 'F' + r);
    if (!(q > 0)) continue;
    const marca = (d.match(/trina|jinko|longi|ja solar|canadian|risen|astronergy|goodwe|growatt|huawei|fronius|deye|solis|sma\b/i) || [''])[0];
    const M = marca ? marca.toLowerCase().replace(/\b\w/g, c => c.toUpperCase()).replace('Goodwe', 'GoodWe').replace('Ja Solar', 'JA Solar').replace('Longi', 'LONGi') : '';
    const pv = R.num('Capex completo', 'L' + r) || 0;
    if (/panel|modulo|módulo/i.test(d)) out.pvPan = (out.pvPan || 0) + pv; else if (/inversor/i.test(d)) out.pvInv = (out.pvInv || 0) + pv;
    if (/panel|modulo|módulo/i.test(d) && !out.panel) {
      out.panel = { q, w: (d.match(/(\d{3})\s*w/i) || [])[1], bifacial: /bifacial/i.test(d), marca: M };
    } else if (/inversor/i.test(d)) {
      out.inversores.push({ q, kw: (d.match(/(\d+[.,]?\d*)\s*kw/i) || [])[1], fase: /trif[aá]sic/i.test(d) ? 'trifásico' : /monof[aá]sic/i.test(d) ? 'monofásico' : '', hibrido: /h[ií]brid/i.test(d), marca: M });
    }
  }
  out.share = out.pvInv > 0 && out.pvPan > 0 ? out.pvInv / (out.pvInv + out.pvPan) : 0;
  out.oferta = quoteOferta(R, out);
  return out;
}

/* Oferta económica como la arma Siigo a partir de la hoja SIGO:
   - cada ítem con su valor IVA incluido (la columna «Vr. Total» suma el Total a Pagar);
   - equipos de energía renovable se separa en paneles e inversor; materiales + medidor van juntos;
   - el servicio de instalación se abre en costo directo, administración, imprevistos y utilidad (con su IVA) si el Excel trae ese desglose;
   - el Total a Pagar es el total con IVA de SIGO (el mismo de la forma de pago); si los ítems no suman exacto, la diferencia se ajusta en paneles;
   - IVA 19 % = suma del IVA de cada ítem; Total Bruto = Total a Pagar − IVA. */
function quoteOferta(R, E) {
  const sg = R.cells('SIGO'); if (!sg.length) return null;
  const tx = x => typeof x.v === 'string' ? x.v.normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim() : '';
  const reA = [/^pv antes (de )?iva$/, /^precio de venta antes (de )?iva$/, /^(suma de )?(pv|precio de venta) antes (de )?iva$/];
  const reE = [/^pv iva incluido$/, /^precio de venta iva incluido$/, /^(suma de )?(pv|precio de venta) iva incluido$/];
  const find = res => { for (const re of res) { const h = sg.filter(x => re.test(tx(x))).sort((a, b) => a.r - b.r || a.c - b.c)[0]; if (h) return h; } };
  const hA = find(reA); if (!hA) return null;
  const hE = sg.filter(x => x.r === hA.r && reE.some(re => re.test(tx(x)))).sort((a, b) => Math.abs(a.c - hA.c - 1) - Math.abs(b.c - hA.c - 1))[0];
  if (!hE) return null;
  const at = {}; sg.forEach(x => { at[x.r + ',' + x.c] = x.v; });
  const n = (r, c) => { const v = at[r + ',' + c]; return typeof v === 'number' && isFinite(v) ? v : 0; };
  const cL = Math.min(...sg.filter(x => x.r === hA.r && typeof x.v === 'string' && x.v.trim()).map(x => x.c));
  const rows = []; let totA = 0, totE = 0;
  for (let r = hA.r + 1; r < hA.r + 30; r++) {
    const l = at[r + ',' + cL]; if (l == null || l === '') continue;
    const t = String(l).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase().trim();
    if (/^total/.test(t)) { totA = n(r, hA.c); totE = n(r, hE.c); break; }
    rows.push({ t, label: String(l).trim(), a: n(r, hA.c), e: n(r, hE.c) });
  }
  if (!rows.length) return null;
  const sumE = rows.reduce((s, x) => s + x.e, 0);
  if (!(totE > 0)) totE = sumE;
  // valor a la derecha de una etiqueta (para «inversores», «cd», «admin»…)
  const right = x => { for (let c = x.c + 1; c <= x.c + 4; c++) { const v = n(x.r, c); if (Math.abs(v) > 1) return v; } return 0; };
  const lab = re => sg.filter(x => re.test(tx(x)));
  const take = (k, re) => rows.find(x => !x.used && re.test(x.t) && (x.used = k));
  const q = E.panel ? E.panel.q : 1, qi = E.inversores.reduce((s, i) => s + (i.q || 0), 0) || 1;
  const items = [];
  const add = (desc, qty, e, a) => items.push({ desc, qty, e, a: a == null ? e : a });
  // 1-2. equipos de energía renovable → paneles e inversor
  const eq = take('eq', /equipos de energ/);
  let iP = -1;
  if (eq) {
    let inv = (lab(/^inversor(es)?$/).map(right).find(v => v > 0 && v < eq.e)) || 0;
    const ivaEq = eq.e - eq.a;
    if (inv > 0) {
      iP = items.length; add(`PANELES SOLARES${E.panel && E.panel.bifacial ? ' BIFACIALES' : ''} (SUMINISTRO DE EQUIPOS DE ENERGIA RENOVABLE)`, q, eq.e - inv, eq.a - inv - ivaEq);
      add('INVERSOR (SUMINISTRO DE EQUIPOS DE ENERGIA RENOVABLE)', qi, inv, inv);
    } else { iP = items.length; add('SUMINISTRO DE EQUIPOS DE ENERGIA RENOVABLE', 1, eq.e, eq.a); }
  }
  // 3. materiales y medidor
  const mat = take('mat', /materiales/), med = take('med', /medidor/);
  if (mat || med) add('SUMINISTRO DE MATERIALES Y/O EQUIPOS', 1, (mat ? mat.e : 0) + (med ? med.e : 0), (mat ? mat.a : 0) + (med ? med.a : 0));
  // 4. estructura
  const es = take('es', /estructura/); if (es) add('ESTRUCTURA METALICA', q, es.e, es.a);
  // 5. diseño
  const di = take('di', /dise/); if (di) add('DISEÑO E INGENIERIA', 1, di.e, di.a);
  // 6-9. instalación (con desglose AIU si está)
  const ins = take('ins', /instalaci/);
  if (ins) {
    const cdL = lab(/^(cd|costo directo)$/);
    let aiu = null;
    for (const c of cdL) {
      const near = re => sg.find(x => x.c === c.c && x.r > c.r && x.r <= c.r + 6 && re.test(tx(x)));
      const ad = near(/^admin/), im = near(/^imp(revistos?)?$/), ut = near(/^ut(ilidad)?$/), iv = near(/^iva$/);
      const v = { cd: right(c), ad: ad ? right(ad) : 0, im: im ? right(im) : 0, ut: ut ? right(ut) : 0, iv: iv ? right(iv) : 0 };
      const s = v.cd + v.ad + v.im + v.ut + v.iv;
      if (v.cd > 0 && Math.abs(s - ins.e) <= Math.max(2, ins.e * 0.01)) { aiu = v; break; }
    }
    if (aiu) {
      add('SERVICIO DE INSTALACION (COSTO DIRECTO)', 1, aiu.cd);
      if (aiu.ad) add('Administración', 1, aiu.ad);
      if (aiu.im) add('Imprevistos', 1, aiu.im);
      if (aiu.ut || aiu.iv) add('Utilidad', 1, aiu.ut + aiu.iv, aiu.ut);
      const dif = ins.e - (aiu.cd + aiu.ad + aiu.im + aiu.ut + aiu.iv); if (Math.abs(dif) > 0.005) items[items.length - 1].e += dif;
    } else add('SERVICIO DE INSTALACION', 1, ins.e, ins.a);
  }
  // 10. RETIE · 11. trámites
  const re = take('re', /retie/); if (re) add('CERTIFICACION RETIE', 1, re.e, re.a);
  const tr = take('tr', /tr[aá]mite/); if (tr) add('TRÁMITE ANTE OR', 1, tr.e, tr.a);
  rows.filter(x => !x.used && (x.e || x.a)).forEach(x => add(x.label.toUpperCase(), 1, x.e, x.a));
  // cuadre con el total de SIGO (lo que se cobra y lo que dice la forma de pago)
  let total = items.reduce((s, x) => s + x.e, 0), ajuste = totE - total;
  if (Math.abs(ajuste) > 0.005 && iP >= 0 && Math.abs(ajuste) <= totE * 0.03) { items[iP].e += ajuste; items[iP].a += ajuste; total = totE; }
  else ajuste = 0;
  const r2 = v => Math.round(v * 100) / 100;
  items.forEach(x => { x.e = r2(x.e); x.a = r2(x.a); });
  total = r2(items.reduce((s, x) => s + x.e, 0));
  const iva = r2(items.reduce((s, x) => s + (x.e - x.a), 0));
  return { items, total, iva, bruto: r2(total - iva), ajuste: r2(ajuste), totalSigo: totE };
}

function quoteDefaults(D, E) {
  const kwp = Math.floor((D.s5.potencia || 0) / 100) / 10;
  const p = E.panel || { q: D.s5.np, w: D.s5.pm, bifacial: false, marca: '' };
  return {
    kwp: String(kwp).replace('.', ','),
    prod: String(Math.floor(D.s5.produccion || 0)),
    paneles: !(p.q || D.s5.np) ? '' : `${p.q || D.s5.np} Paneles solares${p.bifacial ? ' Bifaciales' : ''} ${p.w || D.s5.pm}W${p.marca ? ', marca ' + p.marca : ''}`,
    inversores: (E.inversores.length ? E.inversores : [{ q: 1, kw: '', fase: '', marca: '' }]).map(i =>
      `${i.q} Inversor${i.q > 1 ? 'es' : ''} ${i.hibrido ? 'híbrido' : 'on grid'}${i.fase ? ' ' + i.fase : ''} con smart meter y aplicación, capacidad mínima de ${i.kw ? i.kw.replace('.', ',') + 'kW' : ''}${i.marca ? ', marca ' + i.marca : ''}.`).join('\n'),
  };
}

function fechaLarga(iso) {
  const [y, m, d] = (iso || '').split('-').map(Number);
  if (!y) return { larga: '', dia: '', mes: '', anio: '' };
  return { larga: `${d} de ${qcap(QMESES[m - 1])} del ${y}`, dia: d, mes: qcap(QMESES[m - 1]), anio: y };
}

function quoteHTML(D, f) {
  const B = v => `<b>${qesc(v)}</b>`;
  const F = fechaLarga(f.fecha);
  let O = f.oferta || { items: D.s7.detalle.map(r => ({ desc: String(r[0]).toUpperCase(), qty: 1, e: r[2], a: r[1] })), total: D.s7.total[1], iva: D.s7.total[1] - D.s7.total[0], bruto: D.s7.total[0] };
  // ítem opcional: trámite UPME (valor con IVA del 19 %); si va, suma al total y sale de «No incluye»
  if (f.upme) {
    const e = f.upme.valor || 0, a = Math.round(e / 1.19 * 100) / 100, r2 = v => Math.round(v * 100) / 100;
    O = { items: [...O.items, { desc: f.upme.desc, qty: 1, e, a, k: 0.19, upme: 1 }], total: r2(O.total + e), iva: r2(O.iva + e - a), bruto: r2(O.bruto + a) };
  }
  const items = O.items.map((r, i) => `<tr${r.upme ? ' data-upme="1"' : ''} data-iva="${r.k ? r.k : r.a > 0 ? Math.round((r.e - r.a) / r.a * 1e6) / 1e6 : 0}"><td class="c">${i + 1}</td><td>${qesc(r.desc)}</td><td class="r">${qnum(r.qty)}</td><td class="r qv"><b>${qnum(r.e)}</b></td></tr>`).join('');
  const bruto = O.bruto, total = O.total, iva = O.iva;
  const pagoTxt = l => { const t = String(l).normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
    return /anticipo/.test(t) ? 'Anticipo' : /inversor/.test(t) ? 'Con llegada de inversor' : /panel|estructura/.test(t) ? 'Con llegada de estructura y paneles' : /instalaci/.test(t) ? 'Con instalación realizada y probada' : String(l).trim(); };
  // forma de pago: porcentajes de SIGO sobre el Total a Pagar, para que cuadre con la oferta
  const pagos = D.s7.flujo.map(r => `<p class="qpago" data-pct="${r[1]}">${Math.round(r[1] * 100)}% ${qesc(pagoTxt(r[0]))} (<b>$<span class="qpv">${qnum(Math.round(total * r[1]), 0)}</span></b>)</p>`).join('');
  const inv = String(f.inversores || '').split('\n').filter(Boolean).map(t => `<li><b>${qesc(t)}</b></li>`).join('');
  const head = `
    <div class="qhead">
      <div class="qorg"><img src="data:${ASSETS.icon.data}" alt=""><div><b class="qorgname">SALVA ENERGY SAS</b>NIT 901.854.067-6<br>Calle 96 # 46-99 Oficina 103<br>Tel: (605) 3114351788<br>Barranquilla - Colombia</div></div>
      <div class="qbox"><div class="qtit">Cotización</div><div class="qno">No. ${B(f.numero)}</div>
        <table><tr><th>Para :</th><td>${B(f.para)}</td></tr><tr><th>Nit :</th><td>${B(f.nit)}</td></tr><tr><th>Fecha :</th><td>${B(f.fecha)}</td></tr></table></div>
    </div>`;
  return `
<div class="qflow">${head}
  <p>${qesc(f.ciudad)},  ${B(F.larga)}</p><br>
  <p>${B(f.saludo)},</p><br>
  <p>Es un gusto para nosotros dirigirnos a usted en nombre de Salva Energy, empresa dedicada a brindar soluciones innovadoras y sostenibles en energía renovable y regulada<b>.</b> Nuestro propósito es acompañar a empresas y organizaciones en la transición hacia un modelo energético más eficiente, confiable y responsable con el medioambiente. En Salva Energy nos mueve la pasión por transformar el futuro a través de soluciones energéticas renovables y de energía regulada que generen valor sostenible para nuestros clientes y comunidades.</p>
  <p>Cada proyecto lo asumimos con un firme compromiso, guiados por la ética y la responsabilidad que exige impulsar un cambio positivo en el sector energético. Nuestro equipo trabaja unido, con dedicación, fomentando el trabajo en equipo y la cercanía hacia nuestros clientes, permitiéndonos entender las necesidades de quienes confían en nosotros, siempre con un profundo sentido de pertenencia hacia la misión de aportar al desarrollo del Caribe colombiano y del país. Conscientes de la importancia de garantizar eficiencia y respaldo energético, ponemos a su disposición nuestra experiencia y un equipo altamente calificado para diseñar y ejecutar proyectos que se adapten a sus necesidades específicas, con la seguridad de que encontrará en nosotros un aliado estratégico para alcanzar sus objetivos de sostenibilidad y competitividad.</p><br>
  <p>Agradecemos de antemano la atención prestada y quedamos atentos para ampliar cualquier inquietud.</p><br>
  <p>Marjorie Jiménez</p><p>CEO &amp; Co-founder</p><p>SALVA ENERGY</p><p>www.salva-energy.com</p><p>Barranquilla, Colombia.</p><br>
  <p><b>Asunto: Cotización proyecto de sistema solar</b></p><br>
  <p>SALVA ENERGY pone a consideración la siguiente oferta técnico – económica:</p><br>
  <p>1 ALCANCE TÉCNICO:</p>
  <p><b>Implementación de Sistema Fotovoltaico Conectado a Red</b></p>
  <p>La presente propuesta contempla el desarrollo <b>del proyecto fotovoltaico de ${qesc(f.kwp)} kWp</b>, ubicado ${B(f.ubicacion)}; correspondiente al suministro, instalación, legalización y puesta en operación del sistema de generación solar conectado a red, que generará una producción mensual promedio de: <b>${qesc(f.prod)} kWh-mes,</b> y está compuesto por:</p>
  <h3>Ingeniería y diseño del sistema</h3>
  <ul><li>Diseño eléctrico del sistema fotovoltaico.</li><li>Dimensionamiento de equipos según capacidad instalada.</li><li>Diagramas unifilares del sistema.</li><li>Definición de protecciones eléctricas AC y DC.</li><li>Memorias técnicas requeridas para proceso de legalización.</li></ul>
  <h3>Suministro de energía renovable</h3>
  <p>Se incluye el suministro de todos los equipos y materiales necesarios para el funcionamiento del sistema ${qesc(f.tipoSistema)}, tales como:</p>
  <ul class="qeq"><li><b>${qesc(f.paneles)}</b></li>${inv}</ul>

  <h3>Suministro de equipos y materiales</h3>
  <p>Se incluye el suministro de todos los equipos y materiales necesarios y certificados para la implementación del sistema, tales como:</p>
  <ul><li>Estructura de soporte para módulos (para instalación en cubierta de los paneles, rieles, uniones, grapas, pegante especial)</li><li>Cableado solar DC.</li><li>Protecciones eléctricas AC y DC.</li><li>Tableros eléctricos asociados al sistema.</li><li>Canaletas, tuberías.</li></ul>
  <h3>Instalación del sistema</h3>
  <ul><li>Conexionado del sistema en corriente continua (DC) y corriente alterna (AC).</li><li>Montaje de paneles solares en cubierta con elementos SST.</li><li>Integración del sistema al tablero eléctrico de la instalación.</li><li>Pruebas de funcionamiento y puesta en marcha del sistema.</li><li>Ingeniero supervisor a cargo antes, durante y después del proyecto.</li></ul>
  <h3>Certificación eléctrica</h3>
  <ul><li>Gestión y obtención del <b>Certificado RETIE</b> mediante organismo de inspección acreditado.</li><li>Entrega de documentación técnica requerida para la certificación.</li></ul>
  <h3>Trámites ante el Operador de Red</h3>
  <ul><li>Gestión del proceso de conexión del sistema ante el operador de red <b>${qesc(f.operador)}</b>.</li><li>Radicación de documentación técnica.</li><li>Seguimiento al proceso hasta la aprobación de conexión.</li></ul>
  <h3>NO INCLUYE:</h3>
  <ul><li>Acabados estéticos no contemplados.</li><li>Servicios externos al sistema no detallados.</li><li>Conexión de punto de datos.</li>${f.upme ? '' : '<li>Trámite ante la UPME.</li>'}</ul><br>
  <div class="qofer"><p><b>2 OFERTA ECONÓMICA:</b></p>
  <p>SALVA ENERGY presenta a continuación la oferta económica de los servicios descritos:</p>
  <table class="qtab"><thead><tr><th>Ítem</th><th>Descripción</th><th>Cantidad</th><th>Vr. Total</th></tr></thead><tbody>${items}</tbody></table>
  <table class="qtot"><tr><th>Total Bruto</th><td data-t="bruto"><b>${qnum(bruto)}</b></td></tr><tr><th>Subtotal</th><td data-t="bruto"><b>${qnum(bruto)}</b></td></tr><tr><th>IVA 0%</th><td>0,00</td></tr><tr><th>IVA 19%</th><td data-t="iva"><b>${qnum(iva)}</b></td></tr><tr class="qgt"><th>Total a Pagar</th><td data-t="total"><b>${qnum(total)}</b></td></tr></table></div>

  <p class="qsec">3 &nbsp; TIEMPO DE ENTREGA:</p>
  <ul><li>Diseño: 15 días calendario</li><li>Procura de equipos: 15 días calendario</li><li>Instalación: 15 días calendario</li><li>Pruebas y puesta en servicio: 8 días calendario</li><li>Trámites ante OR: 3-6 meses</li><li>Trámite ante UPME: 6-12 meses</li></ul>
  <p class="qsec">4 &nbsp; GARANTÍA DE LAS INSTALACIONES:</p>
  <ul><li>Estructura de paneles: 10 años</li><li>Materiales e instalación: 2 años</li><li>Paneles solares: 12 años de fabricación, 30 años de garantía de producción</li><li>Inversor: 10 años de garantía</li></ul>
  <p class="qsec">5 &nbsp; CONDICIONES COMERCIALES:</p>
  <p><b>5.1 FORMA DE PAGO:</b></p>
  ${pagos}<br>
  <p><b>5.2 VALIDEZ DE LA OFERTA:</b> Esta oferta tiene validez de 30 días calendario. En caso de no ser aceptada dentro del periodo de validez de la misma, se deberá revisar los valores ofertados de acuerdo a las características del mercado.</p><br>
  <p><b>5.3 CONFIDENCIALIDAD:</b> De acuerdo al principio de buena fe en la etapa precontractual, la presente propuesta tiene un carácter reservado y confidencial, que impide el suministro a terceros de la información aquí contenida. Su uso se limita exclusivamente al destinatario de la oferta.</p>
  <p>(Artículo 863 del Código de Comercio).</p><br><br>
  <p>La presente oferta se presenta a los ${B(F.dia)} días del mes de ${B(F.mes)} del ${B(F.anio)}, y esperamos sea de su total agrado.</p><br>
  <p>Cordialmente,</p><br><br><br>
  <p>Marjorie Katherine Jiménez Guerra</p><p>Gerente de Operaciones</p><p>Salva Energy S.A.S.</p><p>NIT 901.854.067-6</p><p>mkjimenez@salva-energy.com</p><br><br>
  <p>${B(f.asesor)}<br>${qesc(f.asesorCorreo)}<br>${qesc(f.asesorTel)}</p>
</div>`;
}

// ---------- Word (.docx): se arma a partir del documento tal como está en la página (incluye los retoques hechos a mano)
async function quoteDocx(pages) {
  const X = window.docx;
  const { Document, Packer, Paragraph, TextRun, ImageRun, Table, TableRow, TableCell, WidthType, AlignmentType, BorderStyle, ShadingType, Footer, PageNumber, LevelFormat, VerticalAlign } = X;
  const PT = 10, FONT = 'Arial', GRAY = 'E5E5E5', LINE = 'CCCCCC';
  const none = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
  const noB = { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none };
  const line = { style: BorderStyle.SINGLE, size: 4, color: LINE };
  const allB = { top: line, bottom: line, left: line, right: line, insideHorizontal: line, insideVertical: line };
  const W = 12240 - 2 * 720; // ancho útil carta con márgenes de 0,625"

  // texto con negrillas y saltos de línea tal como está en la página
  function runs(node, o = {}) {
    const out = [];
    const walk = (n, bold) => {
      if (n.nodeType === 3) { const t = n.nodeValue.replace(/\s+/g, ' '); if (t) out.push({ _t: t, _o: { bold, font: FONT, size: (o.size || PT) * 2, color: o.color } }); return; }
      if (n.nodeType !== 1) return;
      if (n.tagName === 'BR') { out.push(new TextRun({ break: 1, font: FONT, size: (o.size || PT) * 2 })); return; }
      if (n.tagName === 'IMG') return;
      const b = bold || /^(B|STRONG)$/.test(n.tagName) || /bold|[6-9]00/.test(n.style.fontWeight || '');
      n.childNodes.forEach(c => walk(c, b));
    };
    walk(node, !!o.bold);
    // quita espacios sobrantes al inicio y al final del párrafo
    const txt = out.filter(r => r._t != null);
    if (txt.length) { txt[0]._t = txt[0]._t.replace(/^\s+/, ''); txt[txt.length - 1]._t = txt[txt.length - 1]._t.replace(/\s+$/, ''); }
    for (let i = 1; i < txt.length; i++) if (/\s$/.test(txt[i - 1]._t)) txt[i]._t = txt[i]._t.replace(/^\s+/, '');
    return out.filter(r => r._t == null || r._t !== '').map(r => r._t != null ? new TextRun({ ...r._o, text: r._t }) : r);
  }
  const P = (node, o = {}) => new Paragraph({ children: runs(node, o), alignment: o.align, spacing: { after: o.after != null ? o.after : 30, before: o.before || 0, line: 240 }, numbering: o.bullet ? { reference: 'vi', level: 0 } : undefined, keepNext: o.keepNext, keepLines: true, pageBreakBefore: o.pageBreak });
  const empty = (k) => new Paragraph({ children: [new TextRun({ text: '', size: 12 })], spacing: { after: 0, line: 200 }, keepNext: k });
  const cell = (node, o = {}) => new TableCell({
    children: [new Paragraph({ children: node ? runs(node, o) : [], alignment: o.align, spacing: { after: 0 }, keepNext: o.keep !== false, keepLines: true })],
    width: { size: o.w, type: WidthType.DXA }, shading: o.fill ? { fill: o.fill, type: ShadingType.CLEAR, color: 'auto' } : undefined,
    margins: { top: 30, bottom: 30, left: 100, right: 100 }, verticalAlign: VerticalAlign.CENTER,
  });

  function header(h) {
    const img = h.querySelector('.qorg img'), org = h.querySelector('.qorg div');
    const left = [];
    if (img && img.src.startsWith('data:')) {
      const b64 = img.src.split(',')[1], bin = atob(b64), u = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
      left.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 60 }, children: [new ImageRun({ type: 'png', data: u, transformation: { width: 80, height: 80 } })] }));
    }
    if (org) {
      const name = org.querySelector('.qorgname'), rest = org.cloneNode(true); rest.querySelector('.qorgname') && rest.querySelector('.qorgname').remove();
      if (name) left.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 20 }, children: runs(name, { bold: true, size: 12, color: '123A5C' }) }));
      left.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { after: 0 }, children: runs(rest, { size: 9.5 }) }));
    }
    const box = h.querySelector('.qbox'), right = [];
    if (box) {
      right.push(new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 20 }, children: runs(box.querySelector('.qtit'), { bold: true, size: 18 }) }));
      right.push(new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { after: 160 }, children: runs(box.querySelector('.qno'), { size: 12 }) }));
      const rows = [...box.querySelectorAll('tr')].map(tr => new TableRow({ children: [cell(tr.cells[0], { w: 1400, align: AlignmentType.RIGHT, bold: true }), cell(tr.cells[1], { w: 2800, align: AlignmentType.RIGHT })] }));
      right.push(new Table({ rows, width: { size: 4200, type: WidthType.DXA }, columnWidths: [1400, 2800], alignment: AlignmentType.RIGHT, borders: { top: line, bottom: line, left: line, right: line, insideHorizontal: none, insideVertical: none } }));
    }
    const lw = 3900, rw = W - lw;
    return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [lw, rw], borders: noB, rows: [new TableRow({ children: [
      new TableCell({ children: left, width: { size: lw, type: WidthType.DXA }, borders: noB }),
      new TableCell({ children: right, width: { size: rw, type: WidthType.DXA }, borders: noB }),
    ] })] });
  }

  function offerTable(t) {
    const cw = [700, W - 700 - 1150 - 1700, 1150, 1700], al = [AlignmentType.CENTER, AlignmentType.LEFT, AlignmentType.RIGHT, AlignmentType.RIGHT];
    const rows = [...t.querySelectorAll('tr')].map((tr, i) => new TableRow({ tableHeader: i === 0, cantSplit: true, children: [...tr.cells].map((c, j) =>
      cell(c, { w: cw[j], bold: c.tagName === 'TH', align: c.tagName === 'TH' ? AlignmentType.CENTER : al[j], fill: c.tagName === 'TH' ? GRAY : (i % 2 === 0 ? 'F6F6F6' : undefined) })) }));
    return new Table({ rows, width: { size: W, type: WidthType.DXA }, columnWidths: cw, borders: allB });
  }
  function totTable(t) {
    const cw = [2200, 2200];
    const trs = [...t.querySelectorAll('tr')];
    const rows = trs.map((tr, i) => new TableRow({ cantSplit: true, children: [...tr.cells].map((c, j) =>
      cell(c, { w: cw[j], bold: j === 0, align: AlignmentType.RIGHT, keep: i < trs.length - 1, fill: tr.classList.contains('qgt') ? GRAY : undefined })) }));
    return new Table({ rows, width: { size: 4400, type: WidthType.DXA }, columnWidths: cw, alignment: AlignmentType.RIGHT, borders: noB });
  }

  const kids = [];
  const nodes = pages.flatMap(p => [...p.childNodes]).flatMap(n => n.classList && n.classList.contains('qofer') ? [...n.childNodes] : [n]).filter(n => n.nodeType === 1 || (n.nodeType === 3 && n.nodeValue.trim()));
  let glue = false; // desde «La presente oferta se presenta…» hasta el final va todo junto
  nodes.forEach((n, i) => { if (n.nodeType === 1) n._next = nodes[i + 1]; });
  for (const n of nodes) {
    const t0 = (n.textContent || '').replace(/\s+/g, ' ').trim();
    if (/^La presente oferta se presenta/i.test(t0)) glue = true;
    const nxt = n._next ? (n._next.textContent || '').replace(/\s+/g, ' ').trim() : '';
    const keepWithTable = /OFERTA ECON[ÓO]MICA|presenta a continuaci[óo]n la oferta/i.test(t0);
    const isLast = !n._next;
    if (n.nodeType === 3) { if (n.nodeValue.trim()) kids.push(new Paragraph({ children: [new TextRun({ text: n.nodeValue.trim(), font: FONT, size: PT * 2 })] })); continue; }
    if (n.nodeType !== 1) continue;
    const tg = n.tagName;
    if (n.classList.contains('qhead')) { kids.push(header(n)); kids.push(new Paragraph({ children: [], spacing: { after: 200 } })); }
    else if (tg === 'BR') kids.push(empty(glue && !isLast));
    else if (tg === 'H3' || tg === 'H2' || tg === 'H1') kids.push(P(n, { bold: true, size: 11.5, before: 110, after: 50, keepNext: true }));
    else if (tg === 'UL' || tg === 'OL') { const prev = nodes[nodes.indexOf(n) - 1], corta = prev && prev.classList && prev.classList.contains('qsec') && n.children.length <= 8; // listas de las secciones 3 y 4: no se parten
      [...n.children].forEach((li, k, a) => kids.push(P(li, { bullet: true, after: 0, keepNext: glue || (corta && k < a.length - 1) }))); }
    else if (tg === 'TABLE' && n.classList.contains('qtab')) { kids.push(offerTable(n)); kids.push(new Paragraph({ children: [], spacing: { after: 0, line: 120 }, keepNext: true })); }
    else if (tg === 'TABLE') { kids.push(totTable(n)); kids.push(new Paragraph({ children: [], spacing: { after: 80 } })); }
    else if (n.classList.contains('qsec')) kids.push(P(n, { bold: true, before: 200, keepNext: true }));
    else if (tg === 'DIV' && n.querySelector('p,ul,table')) [...n.children].forEach(c => kids.push(P(c)));
    else kids.push(P(n, { align: tg === 'P' && n.textContent.length > 160 ? AlignmentType.JUSTIFIED : undefined, keepNext: keepWithTable || (glue && !isLast) || (n._next && /^(UL|OL)$/.test(n._next.tagName)) }));
  }

  const doc = new Document({
    creator: 'Salva Energy', title: 'Cotización',
    styles: { default: { document: { run: { font: FONT, size: PT * 2 } } } },
    numbering: { config: [{ reference: 'vi', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 540, hanging: 270 } } } }] }] },
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 648, right: 720, bottom: 648, left: 720 } } },
      footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, children: [new TextRun({ children: [PageNumber.CURRENT, '/', PageNumber.TOTAL_PAGES], font: FONT, size: 16, color: '787878' })] })] }) },
      children: kids,
    }],
  });
  return Packer.toBlob(doc);
}

/* Recalcula la oferta cuando se edita la tabla en la página: cada ítem conserva su tasa de IVA
   (0 % para equipos, 19 % para el resto), y con eso salen IVA, Total Bruto, Total a Pagar y la forma de pago. */
const qparse = t => { const v = parseFloat(String(t).replace(/[^\d,.-]/g, '').replace(/\./g, '').replace(',', '.')); return isFinite(v) ? v : 0; };
function quoteRecalc(host) {
  const rows = [...host.querySelectorAll('.qtab tbody tr')]; if (!rows.length) return;
  let total = 0, iva = 0;
  rows.forEach(tr => { const td = tr.querySelector('.qv'); if (!td) return; const e = qparse(td.textContent), k = parseFloat(tr.dataset.iva) || 0; total += e; iva += e - e / (1 + k); });
  total = Math.round(total * 100) / 100; iva = Math.round(iva * 100) / 100;
  const put = (sel, v, d = 2) => host.querySelectorAll(sel).forEach(td => { if (td.contains(document.activeElement) && td !== document.activeElement) return; const b = td.querySelector('b') || td; b.textContent = qnum(v, d); });
  put('td[data-t="bruto"]', total - iva); put('td[data-t="iva"]', iva); put('td[data-t="total"]', total);
  host.querySelectorAll('.qpago').forEach(p => { const sp = p.querySelector('.qpv'); if (sp) sp.textContent = qnum(Math.round(total * parseFloat(p.dataset.pct)), 0); });
}
// al salir de una celda, deja el valor con el formato 1.234.567,89
function quoteFormatCells(host) {
  host.querySelectorAll('.qtab tbody tr').forEach(tr => { const td = tr.querySelector('.qv'), q = tr.cells[2];
    if (td) { const b = td.querySelector('b') || td; const v = qparse(b.textContent); b.textContent = qnum(v); }
    if (q && q.textContent.trim()) q.textContent = qnum(qparse(q.textContent)); });
  quoteRecalc(host);
}
